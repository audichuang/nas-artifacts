const form = document.getElementById('confirm-public')
const days = document.getElementById('days')
const permanent = document.getElementById('permanent')
const status = document.getElementById('status')
const button = form.querySelector('button')
permanent.addEventListener('change', () => { days.disabled = permanent.checked })
form.addEventListener('submit', async (event) => {
  event.preventDefault()
  button.disabled = true
  try {
    const response = await fetch(form.action, {
      method: 'POST', headers: { 'content-type': 'application/json', 'x-artifact-client': 'viewer' },
      body: JSON.stringify({ days: permanent.checked ? null : days.valueAsNumber })
    })
    const result = await response.json()
    if (!response.ok) throw new Error(result.error?.message ?? '確認失敗')
    form.hidden = true
    status.textContent = result.publicExpiresAt ? `已公開 · ${new Date(result.publicExpiresAt).toLocaleString('zh-TW')} 到期` : '已永久公開'
    const link = document.getElementById('shared-link')
    link.href = result.publicUrl ?? result.url
    link.hidden = false
  } catch (error) {
    status.textContent = error.message
    button.disabled = false
  }
})
