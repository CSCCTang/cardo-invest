/**
 * P2 回归测试：验证 4 条 P2 真的修好了，不是改了代码就算。
 *
 * P2-1 面板没起来时的文案（client.js）
 * P2-2 /api/status 返回 lastRun
 * P2-3 首次引导元素存在
 * P2-4 超长字段被拦（服务端 431 / 前端限长）
 *
 * 用法：node p2test.mjs <包名> <包目录> <工作区>
 */
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { PanelServer } from './server.js'

const pkgName = process.argv[2]
const pkgDir = process.argv[3]
const workspace = process.argv[4]
let failed = 0
const check = (n, ok, d = '') => {
  console.log(`  ${ok ? 'OK ' : 'BAD'} ${n}${d ? ' — ' + d : ''}`)
  if (!ok) failed += 1
}

// ---- P2-1 ----
const clientSrc = readFileSync(join(pkgDir, 'client.js'), 'utf8')
check('P2-1 有 notReady 文案', clientSrc.includes('notReady'))
check('P2-1 文案提示重启 DSH', clientSrc.includes('重启 DSH'))

// ---- P2-3 ----
const html = readFileSync(join(pkgDir, 'panel', 'panel.html'), 'utf8')
check('P2-3 有引导元素', html.includes('id="ws-guide"'))
check('P2-3 有上次运行区', html.includes('id="lastrun"'))
check('P2-3 有续跑按钮', html.includes('id="lr-resume"'))

const panelJs = readFileSync(join(pkgDir, 'panel', 'panel.js'), 'utf8')
check('P2-3 有 showGuide', panelJs.includes('function showGuide'))
check('P2-4 前端拦超长字段', panelJs.includes('maxHeaderSize'))

// ---- P2-2 / P2-4：起服务实测 ----
const panel = new PanelServer({ pkgName, label: pkgName })
try {
  await panel.start()
  const token = panel.issue().split('#')[1]

  const res = await fetch(panel.origin() + '/api/status?t=' + encodeURIComponent(token)
    + '&workspace=' + encodeURIComponent(workspace))
  const d = await res.json()
  check('P2-2 /api/status 有 lastRun 字段', 'lastRun' in d)

  if (workspace) {
    const lr = d.lastRun
    check('P2-2 读到了运行日志', lr !== null,
      lr ? `共 ${lr.totalSteps} 步，失败步=${lr.failedStep ?? '无'}` : '没读到')
    if (lr) {
      check('P2-2 日志含总步数', typeof lr.totalSteps === 'number' && lr.totalSteps > 0)
      check('P2-2 有续跑建议字段', 'resumeFrom' in lr)
    }
  }

  // P2-4：超长 URL 应该拿到 431 人话，而不是 ECONNRESET
  const huge = 'x'.repeat(40000)
  let gotHuman = false
  let gotErr = ''
  try {
    const r = await fetch(panel.origin() + '/api/status?t=' + encodeURIComponent(token) + '&project=' + huge)
    const body = await r.text()
    gotHuman = body.includes('太长') || r.status === 431
    gotErr = `HTTP ${r.status}`
  } catch (e) {
    gotErr = String(e?.cause?.code ?? e?.message ?? e).slice(0, 60)
  }
  check('P2-4 超长请求得到人话而非连接重置', gotHuman, gotErr)

  await panel.stop()
} catch (error) {
  console.log('  BAD 异常 — ' + (error?.message ?? error))
  failed += 1
  await panel.stop().catch(() => {})
}

console.log(failed === 0 ? '\n  结果: PASS' : `\n  结果: FAIL（${failed} 项）`)
process.exit(failed === 0 ? 0 : 1)
