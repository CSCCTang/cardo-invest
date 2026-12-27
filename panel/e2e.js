/**
 * 端到端测试：面板 → spawn 开工.py → SSE 流回 → 进程退出。
 * 用 --check（只校验不跑流水线）验证管道通不通，不污染真实工作区。
 *
 * 用法：node e2e.js <包名> <工作区>
 */
import { PanelServer } from './server.js'

const pkgName = process.argv[2] || 'cardo-invest'
const workspace = process.argv[3]
if (!workspace) {
  console.log('  用法: node e2e.js <包名> <工作区>')
  process.exit(2)
}

const panel = new PanelServer({ pkgName, label: pkgName })
let failed = 0
const check = (n, ok, d = '') => {
  console.log(`  ${ok ? 'OK ' : 'BAD'} ${n}${d ? ' — ' + d : ''}`)
  if (!ok) failed += 1
}

try {
  await panel.start()
  const token = panel.issue().split('#')[1]

  const q = new URLSearchParams({ t: token, workspace, project: '面板自检', check: '1' })
  // 第 4 个参数：包专属参数，形如 direction=老旧小区
  const extra = process.argv[4] || ''
  for (const pair of extra.split('&')) {
    const [k, v] = pair.split('=')
    if (k && v) q.set(decodeURIComponent(k), decodeURIComponent(v))
  }
  const res = await fetch(panel.origin() + '/api/run?' + q)
  check('SSE 已建立', res.status === 200 && (res.headers.get('content-type') || '').includes('text/event-stream'))

  // 逐事件读完整流
  const events = { start: 0, out: 0, err: 0, done: null }
  const lines = []
  const reader = res.body.getReader()
  const decoder = new TextDecoder()
  let buf = ''
  for (;;) {
    const { value, done } = await reader.read()
    if (done) break
    buf += decoder.decode(value, { stream: true })
    const parts = buf.split('\n\n')
    buf = parts.pop() ?? ''
    for (const part of parts) {
      const ev = /^event: (.+)$/m.exec(part)?.[1]
      const dt = /^data: (.+)$/m.exec(part)?.[1]
      if (!ev) continue
      if (ev in events) events[ev] = (events[ev] ?? 0) + 1
      if (dt) {
        try {
          const j = JSON.parse(dt)
          if (j.line) lines.push((ev === 'err' ? '[err] ' : '') + j.line)
          if (ev === 'done') events.done = j.code
        } catch { /* 非 JSON 忽略 */ }
      }
    }
  }

  check('收到 start 事件', events.start > 0)
  check('收到输出行', events.out > 0, `${events.out} 行`)
  check('收到 done 事件', events.done !== null, `退出码 ${events.done}`)
  check('进程退出码为 0', events.done === 0)
  check('输出里含「开工」或「校验」字样', lines.some((l) => /开工|校验|workspace|项目/.test(l)))

  console.log('\n  —— 前 8 行输出 ——')
  for (const l of lines.slice(0, 8)) console.log('    ' + l.slice(0, 100))

  await panel.stop()
} catch (error) {
  console.log('  BAD 异常 — ' + (error?.message ?? error))
  failed += 1
  await panel.stop().catch(() => {})
}

console.log(failed === 0 ? '\n  结果: PASS' : `\n  结果: FAIL（${failed} 项）`)
process.exit(failed === 0 ? 0 : 1)
