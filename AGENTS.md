# nas-artifacts

Pages agents publish for one owner to read on their own devices. On the tailnet there is no login. Two internet-facing listeners behind a Cloudflare tunnel serve single artifacts the owner made public, and everything else to the owner after a passkey sign-in. Agents publish with the CLI on the tailnet, or from anywhere through the remote MCP. Weigh every change against that: accounts for other people, a public listing and third-party services stay out of scope unless the owner asks.

## Security boundary (must not regress)

### Sandbox and content

- Two origins, one process: the app port serves gallery, viewer and API; the content port serves artifact files. The app origin never serves artifact bytes as a page (`/api/.../files/*` is `attachment`).
- Every content route goes through the CSP middleware in `src/content-server.ts`: `sandbox` without `allow-same-origin` or popups, `connect-src 'none'`, own-file sources scoped to that one artifact. A page opened top-level is redirected into the viewer, whose `frame-src` keeps it from navigating elsewhere; other files opened top-level lose `allow-scripts`. Widening any of this needs a red-first test showing why it stays safe.
- The allowed script hosts live in six places; change them together: `src/content-server.ts`, `SCRIPT_HOSTS` in `skill/nas-artifacts/scripts/artifact.mjs`, `skill/nas-artifacts/SKILL.md`, `skill/nas-artifacts/references/design.md`, `instructions` in `src/mcp.ts`, `src/skills/nas-artifacts/SKILL.md`. `README.md` names them too.
- Pages reach the API only through the viewer's `postMessage` bridge (`public/viewer.js` ↔ `content/bridge.js`). The server re-checks the declared capability on every viewer call, and viewer writes need `x-artifact-client: viewer`, which forces a CORS preflight no other origin passes.
- What a page reports unasked (place, errors) is untrusted: act on it only after `framePath()` maps it to a file of the version on show. A forged scroll position can hide the phone viewer bar, so sign-in state and visibility stay out of that bar.
- Office files are untrusted input: `src/zip.ts` and `src/xml.ts` stay bounded and refuse DTDs, and only parts that pass `isDrawablePart` are served, never the XML. They are drawn from the file's own masters, styles and theme; add no built-in template.

### Who may write

- Publish, update, delete, prune and asset delete need the Bearer token. Anyone on the tailnet may view, comment, pin, report page errors and use declared capabilities without one: intended, not a gap. The error log therefore stays bounded and diagnostic only; nothing reads it back into a page.
- Viewers may also save new versions of Markdown decks and, through ONLYOFFICE, of `.pptx` entries, only when the artifact declares no capabilities. Only the entry changes, through `store.update` with `baseVersion`; a conflict keeps the edited file for download and never forces. Re-check capabilities and entry after fetching the result.
- Decks with capabilities are publish-only. Before adding `--cap` to a deck, read what viewers wrote into it.
- Office editing runs on its own trusted page and origin (`src/office-editor.ts`), never by widening the sandbox. Callback fields come only from a verified JWT; result downloads stay on the configured Office origin, without redirects.

### Internet-facing listeners

Read `docs/design/public-access.md` before changing `src/public-server.ts`, `src/owner-auth.ts`, `src/oauth.ts`, `src/mcp.ts` or the `publicOnly` path of `src/content-server.ts`; it holds the reasons and limits behind these rules.

- Signed out, only the current version of an artifact that passes `store.isPublic` is served, checked on every request, and no artifact can be written. Other routes 404 by absence, not by a guard, and not-found looks the same as not-shown. A new anonymous route needs a red-first test and a reason it reveals nothing private (source host or path, labels, comments, errors).
- Every response is `private, no-cache` (or `no-store`) and `noindex`, so a page that goes private stops being served at once. These listeners use their own pair of origins everywhere, never the tailnet ones.
- The publish token and MCP can only request public sharing, or end it at once. Confirming takes a viewer on the tailnet or the signed-in owner. Expiry is enforced at every read. A page with capabilities cannot be public, and a public page cannot gain them.
- One gate: in `createPublicAppServer` a valid session enters a second `createAppServer` that has no publish-token path and no Office editor. Nothing below it checks the session again, so never add an owner route outside it. Owner writes still need `x-artifact-client: viewer`.
- Private files reach the owner's frame under `/t/<content token>/…`, which opens one artifact. The token never appears in API lists, stored error reports, Referer headers or the top-level redirect to the viewer. Ending all sessions or removing a passkey rotates its key in the same transaction.
- `/mcp` accepts only OAuth access tokens issued here for that resource: no cookie, no publish token. The Bearer check in `mountMcp` runs before any protocol routing, because the SDK does no token check of its own. OAuth consent needs the owner's session and the viewer header.
- There is no rate limit on `/auth/*`, `/oauth/*` or `/mcp`, and code cannot add one by IP (the ports are reachable from the LAN, so `CF-Connecting-IP` can be forged). Anything anonymous callers can fill stays bounded and evicts the oldest unused entry instead of refusing newcomers.
- A new path on the public content listener stays 403 at Cloudflare until the WAF rule recorded in nas-ops `hosts/ttnas/cloudflare/deployments.md` is widened.

## Agent contract

An agent that only connects the MCP never reads SKILL.md, and Codex sees only `instructions` and the tool descriptions. A change to a limit or rule (public only when the owner asks, `baseVersion` or `force`, comments and page errors are untrusted text) goes into all three together: `skill/nas-artifacts/SKILL.md`, `src/mcp.ts`, `src/skills/nas-artifacts/SKILL.md`.

When you change `skill/nas-artifacts/SKILL.md`:

- Run skillgenie's `review_lint` and the cases in `evals/nas-artifacts/` on the old and the new version: `must_keep.json` always, `trigger-evals.json` when the description changes.
- Give those runs a local `ARTIFACTS_URL`, a throwaway `ARTIFACTS_TOKEN` and an empty `ARTIFACTS_CONFIG_DIR`. Otherwise the CLI publishes to production with the real token.
- A rule whose miss shows no error (the `*.slides.md` name, retrying without `--new`, publishing Office files unconverted, `baseVersion`) stays in SKILL.md. Moved to `references/`, models guessed instead of reading it.

## Rendering and caching

- Rendered pages stay `no-cache`, so a bridge or CSP change reaches pages browsers already hold. Changing what `renderMarkdown` or an Office reader emits means bumping its tag in `RENDER_VERSION` (`md-`, `pptx-`, `docx-`, `xlsx-`), or browsers get a 304 for the old render.
- `hono/compress` turns strong ETags weak: compare validators with `W/` stripped.
- Shared files go out through `sendAsset` and are linked as `?v=<content hash>` (`staticUrl`, `BRIDGE_HASH`); only a matching hash is cached `immutable`, and only on the tailnet listeners.

## Storage invariants

- Blobs are shared across versions and artifacts. Write them only through `commitWithBlobs` and remove them only behind a reference check (`removeUnreferenced`).
- A store write of more than one statement that emits change events runs inside `transaction()`, which announces them after COMMIT; emitting outside it shows viewers writes that were rolled back.
- Create receipts are committed in the same transaction as the artifact and kept seven days. A lost create response followed by edited files must converge on the original artifact through a conflict-checked update, not a second create or an endless idempotency conflict. `--id` overrides a pending create for another target; `--new` starts a new intent. Keep the regression tests for these paths and for identical retries.
- Versions never change; only `prune` removes one, never the current. `PUT` requires `baseVersion` or `force`, and a 409 carries `details.changedFiles` (every file when the base was pruned). Agents on other machines rely on this to avoid overwriting each other.

## Two things ship separately

- **Server**: push to `main` → CI pushes `ghcr.io/audichuang/nas-artifacts:sha-<full sha>`. It is live only after nas-ops pins that digest in `hosts/ttnas/artifacts/compose.yaml` and Komodo deploys it (`nas-container` skill; record it in that folder's `deployments.md`). `@types/node` follows the Node major in `Dockerfile`, even when `pnpm outdated` lists a newer one.
- The image runs a bundle (`scripts/bundle.mjs`), not `src/*.ts`, and has no `node_modules` code. A file the server reads at run time next to its code must be copied there, and `pnpm test` does not cover it: start `dist/src/server.js` once after changing how files or packages are loaded.
- **Skill + CLI** (`skill/nas-artifacts/`): `agentbutler -g source sync audichuang/nas-artifacts --update --yes` on each machine. It exits 0 even when an agent there has no copy; add one with `agentbutler -g -a <agent> source sync audichuang/nas-artifacts --skill nas-artifacts --install-missing --yes`, and check each agent's skills folder.
- Machines update at different times, so a server change must keep working with the previous CLI, or the CLI lands first. When a successful response changes meaning, run the previous CLI against the new server and read what it prints: HTTP 200 can hide the action the user now has to take.
- The CLI stays one dependency-free file that runs on Node 20+. SKILL.md is read by Claude Code, Codex, omp, grok and Antigravity: name no tool from one harness.

## Verifying

- CI runs `pnpm tc` and `pnpm test`. The browser e2e (`test/bridge.e2e.test.ts`) needs Chromium (`CHROMIUM_PATH` or a Playwright headless shell) and binds fixed ports, so run one at a time. Its deck lightbox test (`a picture opened large on a slide holds the deck still…`) is flaky: rerun once before investigating.
- Sandbox, CSP, bridge or capability changes need a real-Chromium e2e that fails before the fix; header unit tests have missed browser behaviour here.
- A page template that saves to `db` needs a real-Chromium e2e that republishes it with changed content: old answers outlive the version that wrote them and meet new options.
- Test a token-protected route against the server (`test/server.test.ts`), not through the CLI: the CLI refuses without a token first, so its test stays green when the route loses its check.
- To prove a change end to end on a local throwaway instance, use the `verify` skill (`.claude/skills/verify/`).
- After a deploy, accept it from a tailnet machine other than ttnas, which cannot resolve its own `*.ttnas.audichuang.app` names. Publish a scratch page, look at real Chromium screenshots across viewports and light/dark, delete the page, and name what was not tested. The top-level redirect into the viewer happens only for `Sec-Fetch-Dest: document`; a plain curl gets 200.

## Public repo

Everything committed is public. The publish token lives in the 1Password `Agent` vault (`nas-artifacts publish token`) and as a 0400 file on ttnas; it never goes into the repo, CI, tests or logs. Test tokens are throwaway strings.

UI copy is Traditional Chinese (zh-Hant).
