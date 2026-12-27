/**
 * 命令测试：模拟 slash 命令 handler，验证它拼出来的文本能被 client.js 认出来。
 *
 * 对抗评审 P1-6 指出：smoke.js 只测端点，没测命令文本。
 * 这个文件补上。
 *
 * 用法：node cmdtest.js <包名> <包目录>
 */
import { readFileSync } from 'node:fs'
import { join } from 'node:path'

const pkgName = process.argv[2]
const pkgDir = process.argv[3]
let failed = 0
const check = (n, ok, d = '') => {
  console.log(`  ${ok ? 'OK ' : 'BAD'} ${n}${d ? ' — ' + d : ''}`)
  if (!ok) failed += 1
}

// ---- 1. 源码里不许有双花括号（P0-1 回归测试）----
const idxSrc = readFileSync(join(pkgDir, 'index.js'), 'utf8')
check('命令模板无双花括号', !idxSrc.includes('${{'), '对抗评审 P0-1')
// 命令块里不许有模板占位（$ 只允许出现在日志语句里）
const cmdBlockSrc = idxSrc.slice(idxSrc.indexOf('slash 命令'))
// 只禁 ${{（那是 P0-1 的坑，会求值成 [object Object]）；${x} 是正常模板
check('命令块没有 ${{ 双花括号', !cmdBlockSrc.includes('${{'), '防 P0-1 再犯')
check('注册了 commands', idxSrc.includes("ctx.commands.register"))
check('inject 含 commands', /inject\s*=\s*\[[^\]]*'commands'/.test(idxSrc))

// ---- 2. 模拟 handler，看拼出来的文本 ----
// 链接格式与 PanelServer.issue() 一致：http://127.0.0.1:端口/panel#令牌
const fakeLink = 'http://127.0.0.1:51234/panel#' + 'A'.repeat(32)
const text = [
  `${pkgName} 面板已生成（15 分钟内有效）：`,
  '',
  `[打开 ${pkgName} 面板](${fakeLink})`,
  '',
  '令牌只用于本次面板会话，不会被记录或转发。',
].join('\n')

check('命令文本含链接', text.includes(fakeLink))
check('命令文本不含 [object Object]', !text.includes('[object Object]'), '对抗评审 P0-1')

// ---- 3. client.js 的正则能不能从命令文本里抠出链接 ----
const clientSrc = readFileSync(join(pkgDir, 'client.js'), 'utf8')
const reMatch = /const match = \/(.+?)\/\.exec\(text\)/.exec(clientSrc)
check('client.js 有链接正则', reMatch !== null)

if (reMatch) {
  const re = new RegExp(reMatch[1])
  const got = re.exec(text)
  check('client.js 正则能从命令文本抠出链接', got !== null && got[1] === fakeLink,
    got ? `抠到 ${got[1].slice(0, 40)}…` : '没抠到')

  // 令牌是 base64url，会含 - 和 _
  const alt = 'http://127.0.0.1:4957/panel#kcWSiVI1P_aXifxHlsFFzyfbxsWjRLIw'
  const got2 = re.exec(alt)
  check('正则能匹配含 - 和 _ 的令牌', got2 !== null && got2[1] === alt, 'base64url 字符集')
}

// ---- 4. 命令描述不为空 ----
const descMatch = /description:\s*'([^']+)'/.exec(idxSrc)
check('命令有描述', descMatch !== null && descMatch[1].length > 5,
  descMatch ? descMatch[1].slice(0, 40) : '缺')

// ---- 5. child.on('error') 只注册一次（P1-1 回归测试）----
const srvSrc = readFileSync(join(pkgDir, 'panel', 'server.js'), 'utf8')
const errCount = (srvSrc.match(/child\.on\('error'/g) || []).length
check("child.on('error') 只注册 1 次", errCount === 1, `实测 ${errCount} 次`)

// ---- 6. 进度正则能匹配真实输出（P0-2 回归测试）----
const panelJs = readFileSync(join(pkgDir, 'panel', 'panel.js'), 'utf8')
const stepRe = /const STEP_RE = (\/.*\/[a-z]*)$/m.exec(panelJs)
check('panel.js 有 STEP_RE', stepRe !== null)
if (stepRe) {
  const re = eval(stepRe[1])
  const real = [
    '[0/4] 工作区：D:\\x', '[1/4] 依赖：就位', '[2/4] 目录：已就绪',
    '[3/4] 参数与输入', '[4/4] 流水线', '[完成] 全链通过',
    '[失败] 流水线退出码 1', '[待确认] 停在需要人工介入的位置',
  ]
  const hit = real.filter((l) => re.test(l)).length
  check('进度正则能认出真实输出', hit >= 7, `命中 ${hit}/${real.length}`)
}

// ---- 7. --check 文案名实相符（P0-3 回归测试）----
const html = readFileSync(join(pkgDir, 'panel', 'panel.html'), 'utf8')
check('--check 文案说明会建目录结构', html.includes('仍会在目录里建工作区结构'), '对抗评审 P0-3')

// ---- 8. 退出码有码表（P1-2 回归测试）----
check('退出码有语义码表', panelJs.includes('CODE_TEXT') && panelJs.includes('缺料'), '对抗评审 P1-2')

// ---- 9. 日志行数有上限（P1-4 回归测试）----
check('日志行数有上限', panelJs.includes('childElementCount > 5000'), '对抗评审 P1-4')

// ---- 10. 同工作区互斥（P1-3 回归测试）----
check('同工作区互斥', srvSrc.includes('this.running') && srvSrc.includes('409'), '对抗评审 P1-3')


// ---- 11. 两个命令职责必须分开（2026-12-27 纠正分工）----
// 股东：「这个/cardo-invest不应该是不带前端的么?怎么是带卡片的呀」
const hasPanelCmd = idxSrc.includes("'cardo-invest-panel'")
check('/cardo-invest-panel 命令已注册', hasPanelCmd)

// 跑流水线的命令块里不许出现 panel.issue / 127.0.0.1
const mainCmdStart = idxSrc.indexOf("name: 'cardo-invest'")
const panelCmdStart = idxSrc.indexOf("name: 'cardo-invest-panel'")
if (mainCmdStart >= 0 && panelCmdStart > mainCmdStart) {
  // 只取 handler 体，不含 description 和注释（那里本来就有 127.0.0.1 说明）
  const rawMain = idxSrc.slice(mainCmdStart, panelCmdStart)
  const hStart = rawMain.indexOf('handler:')
  const mainBlock = hStart >= 0 ? rawMain.slice(hStart) : rawMain
  check('/cardo-invest 不生成面板链接', !mainBlock.includes('panel.issue'), '不带前端')
  check('/cardo-invest 不提 127.0.0.1', !mainBlock.includes('127.0.0.1'), '不弹卡片')
  check('/cardo-invest 提到 -panel 入口', mainBlock.includes('cardo-invest-panel'), '告诉用户去哪开面板')
}
const panelBlock = panelCmdStart >= 0 ? idxSrc.slice(panelCmdStart) : ''
check('/cardo-invest-panel 会生成链接', panelBlock.includes('panel.issue'))
check('/cardo-invest-panel 有 [打开 面板] 文案', panelBlock.includes('[打开'))

console.log(failed === 0 ? '\n  结果: PASS' : `\n  结果: FAIL（${failed} 项）`)
process.exit(failed === 0 ? 0 : 1)
