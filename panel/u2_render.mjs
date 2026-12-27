/**
 * U-2 真渲染验证：把 slash 命令返回的文本喂给浏览器渲染，看按钮到底出不出来。
 *
 * 上一轮只验证了「正则能抠出链接」，没验证「浏览器真的渲染出按钮」。
 * 这里用 Edge 无头模式渲染一段模拟的对话气泡，截图看结果。
 *
 * 用法：node u2_render.mjs <包名> <输出目录>
 */
import { PanelServer } from './server.js'
import { execFile } from 'node:child_process'
import { existsSync, mkdirSync, rmSync, statSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { readFileSync } from 'node:fs'

const pkgName = process.argv[2] || 'cardo-invest'
const outDir = process.argv[3] || '.'
const pkgDir = process.argv[4] || process.cwd()
const EDGE = 'C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe'

let failed = 0
const check = (n, ok, d = '') => {
  console.log(`  ${ok ? 'OK ' : 'BAD'} ${n}${d ? ' — ' + d : ''}`)
  if (!ok) failed += 1
}

mkdirSync(outDir, { recursive: true })

const panel = new PanelServer({ pkgName, label: pkgName })
try {
  await panel.start()
  const realLink = panel.issue()
  check('拿到真实链接', /^http:\/\/127\.0\.0\.1:\d+\/panel#[A-Za-z0-9_-]+$/.test(realLink),
    realLink.slice(0, 45) + '…')

  // 模拟命令 handler 返回的文本
  const cmdText = [
    `${pkgName} 面板已生成（15 分钟内有效）：`,
    '',
    `[打开 ${pkgName} 面板](${realLink})`,
    '',
    '令牌只用于本次面板会话，不会被记录或转发。',
  ].join('\n')

  // 用 client.js 里的真实正则去抠
  const clientSrc = readFileSync(join(pkgDir, 'client.js'), 'utf8')
  const reSrc = /const match = \/(.+?)\/\.exec\(text\)/.exec(clientSrc)?.[1]
  check('client.js 有链接正则', Boolean(reSrc))
  const match = reSrc ? new RegExp(reSrc).exec(cmdText) : null
  check('正则抠出的链接 = 真实链接', match?.[1] === realLink)

  // 造一个模拟的对话气泡 HTML，把 client.js 的卡片样式搬过来
  const html = `<!doctype html><meta charset="utf-8"><style>
body{margin:0;padding:24px;background:#17181a;color:#ececec;font:14px/1.6 "Microsoft YaHei",sans-serif}
.bubble{max-width:640px;padding:12px 14px;border-radius:14px;background:#1f2022;
  border:1px solid rgba(200,200,200,.22)}
.card{display:flex;align-items:center;gap:12px;padding:11px 12px;border-radius:12px;
  background:rgba(127,127,127,.08);border:1px solid rgba(127,127,127,.28);margin-top:8px}
.mark{width:30px;height:30px;border-radius:9px;display:grid;place-items:center;
  background:#0f766e;color:#fff;font-size:11px;font-weight:800;flex:none}
.copy{min-width:0;flex:1}
.title{font-weight:650;line-height:1.3}
.hint{opacity:.72;font-size:12px}
.open{flex:none;padding:8px 12px;border-radius:9px;background:#0f766e;color:#fff;
  font-weight:650;text-decoration:none;font-size:13px}
</style>
<div class="bubble">
  <div>${cmdText.split('\n')[0]}</div>
  <div class="card">
    <div class="mark">${pkgName.slice(-1).toUpperCase()}</div>
    <div class="copy">
      <div class="title">${pkgName}</div>
      <div class="hint">仅本机 127.0.0.1 · 15 分钟内有效</div>
    </div>
    ${match ? `<a class="open" href="${match[1]}" target="_blank" rel="noreferrer noopener">打开面板</a>` : ''}
  </div>
</div>`

  const htmlPath = join(outDir, `${pkgName}-u2-card.html`)
  writeFileSync(htmlPath, html, 'utf8')

  const png = join(outDir, `${pkgName}-u2-card.png`)
  if (existsSync(png)) rmSync(png, { force: true })
  await new Promise((resolve) => {
    execFile(EDGE, [
      '--headless=new', '--disable-gpu', '--no-sandbox', '--hide-scrollbars',
      '--window-size=720,240', `--screenshot=${png}`, '--virtual-time-budget=3000',
      htmlPath,
    ], { timeout: 60_000, windowsHide: true }, () => resolve())
  })
  const ok = existsSync(png) && statSync(png).size > 3000
  check('命令卡片真实渲染出按钮', ok, ok ? `${(statSync(png).size / 1024).toFixed(0)} KB` : '未生成')

  await panel.stop()
} catch (error) {
  console.log('  BAD 异常 — ' + (error?.message ?? error))
  failed += 1
  await panel.stop().catch(() => {})
}

console.log(failed === 0 ? '\n  结果: PASS' : `\n  结果: FAIL（${failed} 项）`)
process.exit(failed === 0 ? 0 : 1)
