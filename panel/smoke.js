/**
 * 面板冒烟测试：启动 PanelServer，请求各个端点，确认能用。
 * 用法：node smoke.js <包目录>
 */
import { PanelServer } from './server.js'

const pkgName = process.argv[3] || 'cardo-invest'
const label = process.argv[4] || 'Cardo 投资决策'

const panel = new PanelServer({ pkgName, label })
let failed = 0

function check(name, ok, detail = '') {
  console.log(`  ${ok ? 'OK ' : 'BAD'} ${name}${detail ? ' — ' + detail : ''}`)
  if (!ok) failed += 1
}

try {
  await panel.start()
  check('服务已启动', panel.port > 0, `端口 ${panel.port}`)

  // 只监听回环，不是 0.0.0.0
  const addr = panel.server.address()
  check('只监听 127.0.0.1', addr.address === '127.0.0.1', addr.address)

  const link = panel.issue()
  check('签发链接', /^http:\/\/127\.0\.0\.1:\d+\/panel#[A-Za-z0-9_-]+$/.test(link), link.slice(0, 60) + '…')

  const token = link.split('#')[1]

  // 静态三件
  for (const [path, needle] of [['/panel', '<!doctype html>'], ['/panel.css', '--dsw-alias'], ['/panel.js', 'EventSource']]) {
    const res = await fetch(panel.origin() + path)
    const body = await res.text()
    check(`GET ${path}`, res.status === 200 && body.includes(needle), `${res.status} / ${body.length} B`)
  }

  // 无令牌必须 401
  const bad = await fetch(panel.origin() + '/api/status')
  check('无令牌 → 401', bad.status === 401, String(bad.status))

  // 带令牌 → 200
  const good = await fetch(panel.origin() + '/api/status?t=' + encodeURIComponent(token))
  const data = await good.json()
  check('带令牌 → 200', good.status === 200 && data.ok === true, data.label ?? '')

  // 工作区为空必须拒绝
  const noWs = await fetch(panel.origin() + '/api/run?t=' + encodeURIComponent(token))
  check('空工作区 → 400', noWs.status === 400, String(noWs.status))

  // 令牌过期即失效
  panel.tokens.set(token, Date.now() - 1)
  const expired = await fetch(panel.origin() + '/api/status?t=' + encodeURIComponent(token))
  check('过期令牌 → 401', expired.status === 401, String(expired.status))

  await panel.stop()
  check('已关闭', panel.server === undefined)
} catch (error) {
  console.log('  BAD 冒烟测试异常 — ' + (error?.message ?? error))
  failed += 1
  await panel.stop().catch(() => {})
}

console.log(failed === 0 ? '\n  结果: PASS' : `\n  结果: FAIL（${failed} 项）`)
process.exit(failed === 0 ? 0 : 1)
