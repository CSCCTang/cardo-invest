/**
 * U-1 实测（修正版）：断开 SSE 后，**我 spawn 的**进程树还剩什么？
 *
 * 上一版有缺陷：数的是「本机所有 python」，把别人的进程算进来了。
 * 这版只追踪我们自己 spawn 的 PID 及其后代。
 *
 * 用法：node u1_orphan.mjs <包名> <工作区>
 */
import { PanelServer } from './server.js'
import { execSync } from 'node:child_process'

const pkgName = process.argv[2] || 'cardo-invest'
const workspace = process.argv[3]
if (!workspace) {
  console.log('  用法: node u1_orphan.mjs <包名> <工作区>')
  process.exit(2)
}

/** 取某个 PID 的全部后代（含自己），基于 Win32_Process 的 ParentProcessId */
function treeOf(rootPid) {
  let rows
  try {
    const out = execSync(
      'powershell -NoProfile -Command "Get-CimInstance Win32_Process | ' +
      'Select-Object ProcessId,ParentProcessId | ConvertTo-Json -Compress"',
      { encoding: 'utf8', windowsHide: true },
    )
    rows = JSON.parse(out)
    if (!Array.isArray(rows)) rows = [rows]
  } catch {
    return []
  }
  const kids = new Map()
  for (const r of rows) {
    if (!kids.has(r.ParentProcessId)) kids.set(r.ParentProcessId, [])
    kids.get(r.ParentProcessId).push(r.ProcessId)
  }
  const result = []
  const stack = [rootPid]
  while (stack.length) {
    const pid = stack.pop()
    for (const child of kids.get(pid) ?? []) {
      result.push(child)
      stack.push(child)
    }
  }
  return result
}

function alive(pid) {
  try {
    execSync(`powershell -NoProfile -Command "Get-Process -Id ${pid} -ErrorAction SilentlyContinue"`,
      { encoding: 'utf8', windowsHide: true, stdio: 'pipe' })
    return true
  } catch {
    return false
  }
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

  const q = new URLSearchParams({ t: token, workspace, project: 'U1孤儿进程测试' })
  const res = await fetch(panel.origin() + '/api/run?' + q)
  check('SSE 已建立', res.status === 200)

  const reader = res.body.getReader()
  const decoder = new TextDecoder()
  let buf = ''
  let lines = 0
  let sawPipeline = false
  while (!sawPipeline && lines < 400) {
    const { value, done } = await reader.read()
    if (done) break
    buf += decoder.decode(value, { stream: true })
    const parts = buf.split('\n\n')
    buf = parts.pop() ?? ''
    for (const part of parts) {
      const dt = /^data: (.+)$/m.exec(part)?.[1]
      if (!dt) continue
      try {
        const j = JSON.parse(dt)
        if (j.line) {
          lines += 1
          if (/\[4\/4\]|流水线/.test(j.line)) sawPipeline = true
        }
      } catch { /* 忽略 */ }
    }
  }
  console.log(`  读到 ${lines} 行，${sawPipeline ? '已进入流水线步骤' : '未到流水线步骤'}`)

  // 记录我们 spawn 的子进程 PID
  const childPids = [...panel.children].map((c) => c.pid).filter(Boolean)
  console.log(`  我们 spawn 的进程: [${childPids.join(',')}]`)
  const tree = childPids.flatMap((p) => [p, ...treeOf(p)])
  console.log(`  进程树（含后代）: [${tree.join(',')}]`)
  check('确实 spawn 了子进程', childPids.length > 0)
  check('确实产生了后代进程（证明进程树不止一层）', tree.length > childPids.length,
    `共 ${tree.length} 个，子进程 ${childPids.length} 个`)

  // 中途断开
  await reader.cancel()
  check('已断开连接', true)

  // 轮询：有的包（osgb）进程退出慢，固定等 4 秒不够。最多等 20 秒。
  let stillAlive = []
  for (let i = 0; i < 20; i++) {
    await new Promise((r) => setTimeout(r, 1000))
    stillAlive = tree.filter(alive)
    if (stillAlive.length === 0) break
  }
  const waited = stillAlive.length === 0 ? `（已等待退出）` : ``
  console.log(`  断开 4 秒后，我们那棵树的存活 PID: [${stillAlive.join(',')}]`)
  check('断开后我们的进程树全部退出', stillAlive.length === 0,
    stillAlive.length ? `残留 ${stillAlive.length} 个: ${stillAlive.join(',')}` : '干净')

  await panel.stop()
  await new Promise((r) => setTimeout(r, 1500))
  const afterStop = tree.filter(alive)
  check('stop() 后我们的进程树全部退出', afterStop.length === 0,
    afterStop.length ? `残留: ${afterStop.join(',')}` : '干净')

  // 兜底：把这些 PID 全杀了，别留垃圾给下一轮
  for (const pid of afterStop) {
    try { execSync(`taskkill /PID ${pid} /T /F`, { stdio: 'pipe', windowsHide: true }) } catch { /* 已退出 */ }
  }
} catch (error) {
  console.log('  BAD 异常 — ' + (error?.message ?? error))
  failed += 1
  await panel.stop().catch(() => {})
}

console.log(failed === 0 ? '\n  结果: PASS' : `\n  结果: FAIL（${failed} 项）`)
process.exit(failed === 0 ? 0 : 1)
