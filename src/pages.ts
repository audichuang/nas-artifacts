import type { ArtifactDetail, ArtifactSummary, PublicRequest } from './artifact-store.ts'
import type { Config } from './config.ts'
import { readFileSync } from 'node:fs'
import { staticUrl } from './assets.ts'
import { escapeHtml } from './content-render.ts'

function inlineJson(value: unknown): string {
  return JSON.stringify(value).replace(/</g, '\\u003c')
}

// Lucide icons (ISC), inlined once per page so `<use href="#i-…">` needs no request and no CSP source.
const ICONS = readFileSync(new URL('../public/icons.svg', import.meta.url), 'utf8')
const icon = (name: string): string => `<svg class="icon" aria-hidden="true"><use href="#i-${name}"/></svg>`

function shell(title: string, body: string, script: string, data: unknown): string {
  return `<!doctype html>
<html lang="zh-Hant">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>${escapeHtml(title)}</title>
<link rel="icon" href="/static/favicon.svg">
<link rel="stylesheet" href="${staticUrl('app.css')}">
</head>
<body>
${ICONS}${body}
<script id="page-data" type="application/json">${inlineJson(data)}</script>
<script type="module" src="${staticUrl(script)}"></script>
</body>
</html>`
}

export function galleryPage(config: Config, options: { account?: boolean } = {}): string {
  return shell(
    'Artifacts',
    `<header class="topbar">
  <a class="brand" href="/"><span class="brand-mark" aria-hidden="true"></span>Artifacts</a>
  <label class="search">
    <span class="visually-hidden">搜尋</span>
    ${icon('search')}
    <input id="search" type="search" placeholder="搜尋標題、內文或來源資料夾" autocomplete="off">
    <kbd aria-hidden="true">/</kbd>
  </label>${options.account ? `\n  <a class="icon-button" href="/account" title="帳號:passkey、登出" aria-label="帳號">${icon('user-round')}</a>` : ''}
</header>
<main class="gallery">
  <p id="status" class="muted" role="status"></p>
  <ul id="list" class="cards"></ul>
  <button id="more" class="button" hidden>載入更多</button>
</main>
<script type="speculationrules">{"prefetch":[{"where":{"href_matches":"/a/*"},"eagerness":"moderate"}]}</script>`,
    'gallery.js',
    { appOrigin: config.appOrigin }
  )
}

export function notFoundPage(): string {
  return `<!doctype html>
<html lang="zh-Hant">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>找不到這個頁面</title>
<link rel="icon" href="/static/favicon.svg">
<link rel="stylesheet" href="${staticUrl('app.css')}">
</head>
<body>
<header class="topbar"><a class="brand" href="/"><span class="brand-mark" aria-hidden="true"></span>Artifacts</a></header>
<main class="gallery">
  <h1>找不到這個頁面</h1>
  <p class="muted">它可能已經被刪除,或網址不完整。</p>
  <p><a class="button" href="/">回到列表</a></p>
</main>
</body>
</html>`
}

/** `grant`: on the owner's public app, where the frame reads files (under a content token) and until when. */
export function viewerPage(config: Config, detail: ArtifactDetail, version: number, path?: string, grant?: { contentBase: string; expiresAt: number }): string {
  const row = detail.versions.find((candidate) => candidate.version === version)
  return shell(
    row?.title ?? detail.title,
    `<header class="topbar viewer-bar">
  <a class="icon-button" href="/" title="所有 Artifacts" aria-label="所有 Artifacts">${icon('arrow-left')}</a>
  <div class="viewer-title">
    <span class="artifact-icon" aria-hidden="true" style="view-transition-name: a-${escapeHtml(detail.id)}">${escapeHtml(detail.icon ?? '')}</span>
    <h1 id="title">${escapeHtml(row?.title ?? detail.title)}</h1>
  </div>
  <label class="version-picker">
    <span class="visually-hidden">版本</span>
    <select id="version"><button><selectedcontent></selectedcontent></button></select>
  </label>
  <div class="bar-actions" role="toolbar" aria-label="這份 Artifact" focusgroup="toolbar wrap">
    <button id="pin" class="icon-button" type="button" aria-pressed="false" title="釘選" aria-label="釘選">${icon('star')}</button>
    <button id="edit" class="button" type="button" aria-expanded="false" title="編輯這份簡報" hidden>${icon('pencil')}<span class="label">編輯</span></button>
    <button id="changes" class="icon-button" type="button" title="這版改了什麼" aria-label="這版改了什麼" hidden>${icon('git-compare')}</button>
    <button id="errors" class="button danger" type="button" title="這頁執行時發生的錯誤" hidden>${icon('triangle-alert')}<span id="error-count"></span></button>
    <button id="toggle-comments" class="button" type="button" aria-expanded="false" title="留言">${icon('message-circle')}<span class="label">留言</span><span id="comment-count" class="count"></span></button>
    <button id="more-actions" class="icon-button" type="button" popovertarget="more-menu" aria-haspopup="menu" aria-expanded="false" title="更多" aria-label="更多動作">${icon('ellipsis-vertical')}</button>
  </div>
  <div id="more-menu" class="menu" popover>
    <div role="menu" aria-label="更多動作" focusgroup="menu nomemory">
      <button id="copy" class="menu-item" type="button" role="menuitem">${icon('link')}複製連結</button>
      <button id="fullscreen" class="menu-item" type="button" role="menuitem">${icon('maximize-2')}全螢幕</button>
      <button id="print" class="menu-item" type="button" role="menuitem" hidden>${icon('printer')}列印或存成 PDF</button>
      <a id="export-pptx" class="menu-item" href="#" download role="menuitem" hidden>${icon('file-down')}<span class="label">下載成 PowerPoint(PPTX)</span></a>
      <hr>
      <button id="menu-delete" class="menu-item danger" type="button" role="menuitem">${icon('trash-2')}刪除</button>
    </div>
  </div>
</header>
<a id="public-link" class="button public-chip" href="#" target="_blank" rel="noopener" title="任何人拿到連結都能看(唯讀)" hidden>公開</a>
<div class="viewer">
  <section id="editor" class="editor" aria-label="編輯簡報" hidden>
    <div class="comments-head">
      <h2>編輯簡報</h2>
      <div class="comments-head-actions">
        <span id="editor-status" class="muted small" role="status"></span>
        <button id="close-editor" class="icon-button" type="button" aria-label="關閉編輯" title="關閉編輯">${icon('x')}</button>
      </div>
    </div>
    <textarea id="editor-source" spellcheck="false" aria-label="簡報原始碼(Markdown)"></textarea>
    <div class="editor-foot">
      <span class="muted small"><code>---</code> 換頁 · <code>???</code> 講稿 · <code>|||</code> 分欄</span>
      <button id="save-deck" class="button primary" type="button" disabled>儲存(⌘S)</button>
    </div>
  </section>
  <iframe id="frame" title="Artifact"
    sandbox="allow-scripts allow-forms allow-modals allow-downloads"
    allow="clipboard-write; fullscreen"></iframe>
  <aside id="comments" class="comments" hidden>
    <div class="comments-head">
      <h2>留言</h2>
      <div class="comments-head-actions">
        <label class="muted small"><input id="show-resolved" type="checkbox"> 顯示已解決</label>
        <button id="close-comments" class="icon-button" type="button" aria-label="關閉留言" title="關閉留言">${icon('x')}</button>
      </div>
    </div>
    <ol id="threads" class="threads"></ol>
    <form id="comment-form" class="comment-form">
      <textarea id="comment-body" rows="3" placeholder="留言…(⌘/Ctrl+Enter 送出)" required></textarea>
      <div class="comment-form-row">
        <span id="reply-target" class="muted small"></span>
        <button class="button primary" type="submit">送出</button>
      </div>
    </form>
  </aside>
</div>
<dialog id="error-dialog" class="error-dialog" closedby="any">
  <div class="comments-head">
    <h2>頁面錯誤</h2>
    <button id="close-errors" class="icon-button" type="button" aria-label="關閉" title="關閉" commandfor="error-dialog" command="close">${icon('x')}</button>
  </div>
  <p class="muted small error-hint">這個版本被開啟時發生的錯誤。Agent 可用 <code>artifact errors ${escapeHtml(detail.id)}</code> 讀取。</p>
  <ol id="error-list" class="threads"></ol>
</dialog>
<dialog id="diff-dialog" class="error-dialog diff-dialog" closedby="any">
  <div class="comments-head">
    <h2 id="diff-title">這版改了什麼</h2>
    <button id="close-diff" class="icon-button" type="button" aria-label="關閉" title="關閉" commandfor="diff-dialog" command="close">${icon('x')}</button>
  </div>
  <p id="diff-meta" class="muted small error-hint"></p>
  <div id="diff-files" class="diff-files"></div>
</dialog>
<div id="toast" class="toast" role="status" hidden><span id="toast-text"></span><button id="toast-action" class="link-button toast-action" type="button" hidden></button></div>`,
    'viewer.js',
    {
      appOrigin: config.appOrigin,
      contentOrigin: config.contentOrigin,
      contentBase: grant?.contentBase ?? config.contentOrigin,
      contentExpiresAt: grant?.expiresAt ?? null,
      // Signed in on the public app: deleting needs the publish token, which only the tailnet takes.
      canDelete: !grant,
      officeEnabled: Boolean(config.office),
      artifact: detail,
      // Where anyone may open it, when the publisher made it public and the public listeners are on.
      publicUrl: config.public && detail.visibility === 'public' && detail.capabilities.length === 0 ? `${config.public.appOrigin}/a/${detail.id}` : null,
      version,
      path
    }
  )
}

export function officeEditorPage(session: { id: string; artifactId: string; title: string }, officeUrl: string): string {
  return shell(
    `編輯 · ${session.title}`,
    `<header class="topbar">
  <button id="office-close" class="button" type="button" disabled>返回檢視</button>
  <h1 class="office-title">${escapeHtml(session.title)}</h1>
  <span id="office-status" class="muted small" role="status">正在開啟編輯器…</span>
  <a id="office-result" class="button" hidden download>下載編輯結果</a>
  <a id="office-back" class="button" href="/a/${session.artifactId}" hidden>返回檢視</a>
</header>
<main class="office-workspace"><div id="office-editor"></div></main>`,
    'office-editor.js',
    { artifactId: session.artifactId, sessionId: session.id, officeUrl }
  )
}

export function publicConfirmationPage(artifact: ArtifactSummary, request: PublicRequest): string {
  return `<!doctype html>
<html lang="zh-Hant">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta name="robots" content="noindex, nofollow">
<title>確認公開 · Artifacts</title>
<link rel="icon" href="/static/favicon.svg">
<link rel="stylesheet" href="${staticUrl('app.css')}">
</head>
<body class="auth-page">
<main class="auth-card">
    <h1>確認公開分享</h1>
    <p><strong>${escapeHtml(artifact.title)}</strong> · v${request.version}</p>
    <p class="muted">確認後，任何拿到連結的人都可以閱讀最新版（唯讀），不需要登入。</p>
    <a href="/a/${artifact.id}?v=${request.version}" target="_blank" rel="noopener noreferrer">先檢視內容 ↗</a>
    <form id="confirm-public" method="POST" action="/api/confirm-public/${request.code}">
      <label class="field" for="days">公開天數<input id="days" name="days" type="number" min="1" max="36500" step="1" value="${request.days ?? 30}" ${request.days === null ? 'disabled' : ''} required></label>
      <label class="permanent-choice"><input id="permanent" name="permanent" type="checkbox" ${request.days === null ? 'checked' : ''}> 永久公開</label>
      <p class="muted small">到期後自動回到私人。此確認連結只可使用一次。</p>
      <button type="submit" class="button primary">確認公開</button>
    </form>
    <p id="status" role="status" class="muted"></p>
    <a id="shared-link" hidden>開啟公開連結 ↗</a>
</main>
<script type="module" src="${staticUrl('confirm-public.js')}"></script>
</body>
</html>`
}
