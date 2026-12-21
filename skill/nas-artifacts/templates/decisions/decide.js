// Turns every <div class="decision" data-id="…" data-options="A|B" data-recommend="A"> on the page into a choice
// plus a note that the reader saves to the shared db (publish with --cap db). Agents read the answers back with
// `node artifact.mjs db list <artifact-id> picks`: one doc per decision id, { choice, note, at }.
// Every card also offers 「都不要，看備註」: the answer is then in the note.
(function () {
  var COLLECTION = 'picks'
  var NONE = '都不要，看備註'
  var boxes = [].slice.call(document.querySelectorAll('.decision[data-id]'))
  var summary = document.getElementById('decision-summary')
  var style = document.createElement('style')
  style.textContent = [
    '.decision{border:1px solid var(--border);border-radius:8px;padding:12px 16px;margin:16px 0;background:var(--surface)}',
    '.decision fieldset{border:0;margin:0;padding:0;min-width:0}',
    '.decision legend{font-weight:600;padding:0;margin-bottom:8px}',
    '.decision label.opt{display:flex;gap:8px;align-items:flex-start;padding:8px 0;min-height:44px;cursor:pointer}',
    '.decision input[type=radio]{width:20px;height:20px;margin:2px 0 0;flex:none}',
    '.decision .rec{font-size:13px;color:var(--link);border:1px solid currentColor;border-radius:999px;padding:0 8px;margin-left:4px;white-space:nowrap}',
    '.decision textarea{display:block;width:100%;box-sizing:border-box;min-height:64px;margin-top:8px;font:inherit;font-size:16px;padding:8px;border:1px solid var(--border);border-radius:6px;background:var(--bg);color:var(--text)}',
    '.decision .state{font-size:13px;color:var(--muted);margin-top:4px;min-height:1.4em}',
    '.decision.done{border-color:var(--link)}',
    '#decision-summary{font-weight:600}'
  ].join('')
  document.head.appendChild(style)

  var saved = {}
  var timers = {}

  function build(box) {
    var id = box.dataset.id
    var options = (box.dataset.options || '').split('|').map(function (s) { return s.trim() }).filter(Boolean).concat(NONE)
    var fs = document.createElement('fieldset')
    var legend = document.createElement('legend')
    legend.textContent = '你的決定'
    fs.appendChild(legend)
    options.forEach(function (option) {
      var label = document.createElement('label')
      label.className = 'opt'
      var radio = document.createElement('input')
      radio.type = 'radio'
      radio.name = 'decision-' + id
      radio.value = option
      radio.addEventListener('change', function () { save(box) })
      var text = document.createElement('span')
      text.textContent = option
      if (option === box.dataset.recommend) {
        var rec = document.createElement('span')
        rec.className = 'rec'
        rec.textContent = '建議'
        text.appendChild(rec)
      }
      label.appendChild(radio)
      label.appendChild(text)
      fs.appendChild(label)
    })
    var note = document.createElement('textarea')
    note.placeholder = '備註（可選）：為什麼、或想要別的做法'
    note.setAttribute('aria-label', '備註')
    note.addEventListener('input', function () {
      clearTimeout(timers[id])
      timers[id] = setTimeout(function () { timers[id] = null; save(box) }, 800)
    })
    fs.appendChild(note)
    var state = document.createElement('div')
    state.className = 'state'
    state.setAttribute('aria-live', 'polite')
    fs.appendChild(state)
    box.appendChild(fs)
  }

  function parts(box) {
    var checked = box.querySelector('input[type=radio]:checked')
    return { checked: checked, note: box.querySelector('textarea'), state: box.querySelector('.state') }
  }

  function save(box) {
    var p = parts(box)
    var data = { choice: p.checked ? p.checked.value : null, note: p.note.value.trim(), at: Date.now() }
    p.state.textContent = '儲存中…'
    artifact.db.set(COLLECTION, box.dataset.id, data).then(function () {
      saved[box.dataset.id] = data
      p.state.textContent = '已儲存 ' + new Date(data.at).toLocaleTimeString('zh-TW', { hour: '2-digit', minute: '2-digit' })
      paint()
    }, function (e) { p.state.textContent = '沒有存到：' + ((e && e.message) || e) })
  }

  function paint() {
    var done = 0
    boxes.forEach(function (box) {
      var data = saved[box.dataset.id]
      var p = parts(box)
      var decided = false
      if (data) {
        box.querySelectorAll('input[type=radio]').forEach(function (r) { r.checked = r.value === data.choice; if (r.checked) decided = true })
        // A newer version of the page can reword or drop the option picked earlier.
        if (data.choice && !decided) p.state.textContent = '選項改過了，之前選的「' + data.choice + '」已不在，請重選。'
        // Never overwrite a note the reader is typing.
        if (document.activeElement !== p.note && !timers[box.dataset.id]) p.note.value = data.note || ''
      }
      box.classList.toggle('done', decided)
      if (decided) done++
    })
    if (summary) summary.textContent = '已決定 ' + done + ' / ' + boxes.length + ' 項' + (done === boxes.length ? '，可以回去叫 agent 繼續了。' : '')
  }

  // Any change (from this or another device, or a resync after reconnecting) re-reads everything.
  var running = false, again = false
  async function refresh() {
    if (running) { again = true; return }
    running = true
    try {
      do {
        again = false
        var next = {}, after
        do {
          var page = await artifact.db.list(COLLECTION, after ? { limit: 100, after: after } : { limit: 100 })
          page.docs.forEach(function (d) { next[d.id] = d.data })
          after = page.next
        } while (after)
        saved = next
        paint()
      } while (again)
    } catch (e) {
      if (summary) summary.textContent = '讀不到已存的決定：' + ((e && e.message) || e)
    } finally { running = false }
  }

  boxes.forEach(build)
  if (!window.artifact) {
    if (summary) summary.textContent = '請從 Artifacts 檢視頁開啟這頁，才能選擇並儲存。'
    boxes.forEach(function (box) { box.querySelectorAll('input,textarea').forEach(function (el) { el.disabled = true }) })
    return
  }
  artifact.db.subscribe(function () { refresh() })
  refresh()
})()
