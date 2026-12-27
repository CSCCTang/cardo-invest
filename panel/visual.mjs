/**
 * U-3 视觉验证：用本机 Edge 无头模式截面板真实渲染图。
 *
 * 上一轮说「环境没浏览器控制，视觉验证不可用」—— 那是偷懒。
 * Edge 自带 --headless --screenshot，不需要装 puppeteer/playwright。
 *
 * ⚠️ 踩过的坑：一开始用 spawnSync 调 Edge，必然 ETIMEDOUT。
 * 因为 spawnSync 会阻塞 node 的事件循环，而面板服务就跑在同一个进程里，
 * Edge 连不上服务，只能干等到超时。所以这里必须用异步 spawn + await。
 *
 * 用法：node visual.mjs <包名> <输出目录>
 */
import { PanelServer } from './server.js'
import { execFile } from 'node:child_process'
import { existsSync, mkdirSync, rmSync, statSync } from 'node:fs'
import { join } from 'node:path'

const pkgName = process.argv[2] || 'cardo-invest'
const outDir = process.argv[3] || '.'
const EDGE = 'C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe'

let failed = 0
const check = (n, ok, d = '') => {
  console.log(`  ${ok ? 'OK ' : 'BAD'} ${n}${d ? ' — ' + d : ''}`)
  if (!ok) failed += 1
}

if (!existsSync(EDGE)) {
  console.log('  BAD 本机没有 Edge，无法截图')
  process.exit(1)
}
mkdirSync(outDir, { recursive: true })

/** 异步调用 Edge —— 不能阻塞事件循环，否则服务自己没响应 */
function shoot(url, out, extra = []) {
  if (existsSync(out)) rmSync(out, { force: true })
  return new Promise((resolve) => {
    execFile(EDGE, [
      '--headless=new',
      '--disable-gpu',
      '--no-sandbox',
      '--hide-scrollbars',
      '--window-size=1000,1500',
      `--screenshot=${out}`,
      '--virtual-time-budget=6000',
      ...extra,
      url,
    ], { timeout: 90_000, windowsHide: true }, () => {
      // Edge 无头模式退出码常非 0，只看图有没有出来
      resolve(existsSync(out) && statSync(out).size > 5000)
    })
  })
}

const panel = new PanelServer({ pkgName, label: pkgName })
try {
  await panel.start()
  const token = panel.issue().split('#')[1]
  const url = `${panel.origin()}/panel#${token}`
  check('面板已启动', true, url.slice(0, 46) + '…')

  const light = join(outDir, `${pkgName}-light.png`)
  check('截图 · 浅色', await shoot(url, light),
    existsSync(light) ? `${(statSync(light).size / 1024).toFixed(0)} KB` : '未生成')

  const dark = join(outDir, `${pkgName}-dark.png`)
  check('截图 · 深色', await shoot(url, dark, ['--force-dark-mode']),
    existsSync(dark) ? `${(statSync(dark).size / 1024).toFixed(0)} KB` : '未生成')

  const bare = join(outDir, `${pkgName}-notoken.png`)
  check('截图 · 无令牌态', await shoot(`${panel.origin()}/panel`, bare),
    existsSync(bare) ? `${(statSync(bare).size / 1024).toFixed(0)} KB` : '未生成')

  await panel.stop()
} catch (error) {
  console.log('  BAD 异常 — ' + (error?.message ?? error))
  failed += 1
  await panel.stop().catch(() => {})
}

console.log(failed === 0 ? '\n  结果: PASS' : `\n  结果: FAIL（${failed} 项）`)
process.exit(failed === 0 ? 0 : 1)
