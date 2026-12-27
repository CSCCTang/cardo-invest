/**
 * 命令真跑验证：模拟 /cardo-xxx 的 handler，看它是不是真的 spawn 了 开工.py。
 *
 * 股东：「/cardo-invest 不应该是不带前端的么?怎么是带卡片的呀」
 * 所以要证明：这条命令真的在干活，不是弹卡片。
 *
 * 用法：node cmdreal.mjs <包名> <包目录> <工作区>
 */
import { readFileSync } from 'node:fs'
import { join } from 'node:path'

const pkgName = process.argv[2]
const pkgDir = process.argv[3]
const workspace = process.argv[4]
let failed = 0
const check = (n, ok, d = '') => {
  console.log(`  ${ok ? 'OK ' : 'BAD'} ${n}${d ? ' — ' + d : ''}`)
  if (!ok) failed += 1
}

const src = readFileSync(join(pkgDir, 'index.js'), 'utf8')

// ---- 静态检查：命令块必须是「跑」不是「弹」----
const mainIdx = src.indexOf(`name: '${pkgName}',`)
const panelIdx = src.indexOf(`name: '${pkgName}-panel'`)
const mainBlock = src.slice(mainIdx, panelIdx > mainIdx ? panelIdx : undefined)

check('/cardo-xxx 里有 spawn', mainBlock.includes('spawn('), '真的起进程')
check('/cardo-xxx 里有 开工.py', mainBlock.includes('开工.py'), '调对脚本')
check('/cardo-xxx 里没有 panel.issue', !mainBlock.includes('panel.issue'), '不弹卡片')
check('/cardo-xxx 没有 127.0.0.1 链接', !mainBlock.includes('127.0.0.1/panel'), '不带前端')
check('/cardo-xxx 提示去哪开面板', mainBlock.includes(`${pkgName}-panel`), '指路')

// ---- 动态检查：把 handler 抠出来真跑 ----
// 用正则提取 handler 体，包进一个可执行函数
// 用大括号配平抠 handler 体（2026-12-27：正则会被内部嵌套的 } 打断）
const hs = mainBlock.indexOf('handler: async')
let body = ''
if (hs >= 0) {
  const bs = mainBlock.indexOf('{', hs)
  let depth = 0, i = bs
  for (; i < mainBlock.length; i++) {
    if (mainBlock[i] === '{') depth++
    else if (mainBlock[i] === '}') { depth--; if (depth === 0) break }
  }
  body = mainBlock.slice(bs + 1, i)
}
check('能提取 handler', body.trim().length > 0)
if (!body.trim()) {
  console.log(failed === 0 ? '\n  结果: PASS' : `\n  结果: FAIL（${failed} 项）`)
  process.exit(1)
}

// 拼一个可执行的 handler：把 import 换成顶部静态 import
body = body
  .replace(/await import\('node:fs'\)/g, 'fsMod')
  .replace(/await import\('node:child_process'\)/g, 'cpMod')
  .replace(/await import\('node:path'\)/g, 'pathMod')
const fsMod = await import('node:fs')
const cpMod = await import('node:child_process')
const pathMod = await import('node:path')
const skillDir = join(pkgDir, 'skills', pkgName)

// eslint-disable-next-line no-new-func
const handler = new Function('fsMod', 'cpMod', 'pathMod', 'skillDir', `return (async (invocation) => {${body}})`)(
  fsMod, cpMod, pathMod, skillDir,
)

// ---- 不带参数：应该报错让人填路径 ----
const r1 = await handler({ rawInput: '' })
check('不带路径 → 提示填路径', r1.kind === 'error' && r1.text.includes('请带上工作区目录'),
  r1.kind)
check('不带路径 → 没跑流水线', !r1.text.includes('跑完'), '没有 spawn')

// ---- 带不存在路径：应该报错 ----
const r2 = await handler({ rawInput: 'Z:\\不存在的路径\\xyz' })
check('路径不存在 → 报错', r2.kind === 'error' && r2.text.includes('不存在'))

// ---- 带真路径：应该真跑 ----
if (workspace) {
  console.log('  … 真跑一次（可能要几十秒）')
  const t0 = Date.now()
  const r3 = await handler({ rawInput: workspace })
  const sec = ((Date.now() - t0) / 1000).toFixed(1)
  const text = String(r3.text ?? '')
  check('带路径 → 真的跑了', r3.kind === 'success' || r3.kind === 'error', `${sec}s`)
  check('输出里有流水线字样', /开工|就位|流水线|退出码/.test(text), '是真实输出')
  check('输出里没有卡片链接', !text.includes('/panel#'), '不走前端')
  console.log('  --- 返回内容前 6 行 ---')
  for (const ln of text.split('\n').slice(0, 6)) console.log('    ' + ln.slice(0, 90))
}

console.log(failed === 0 ? '\n  结果: PASS' : `\n  结果: FAIL（${failed} 项）`)
process.exit(failed === 0 ? 0 : 1)
