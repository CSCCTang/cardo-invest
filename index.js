// cardo-invest 的 Host 半：注册 skill + 起面板服务。
// 依据《dsh 插件开发标准（现行版）》5.1、6.1，以及 tcsensen 已验证的 panel 做法。
import { readFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'

import { PanelServer } from './panel/server.js'

export const name = 'cardo-invest'
export const inject = ['skills', 'commands']

const here = dirname(fileURLToPath(import.meta.url))
const skillDir = join(here, 'skills', 'cardo-invest')

function skillBody(raw) {
  // 去掉 YAML frontmatter：模型侧只接正文
  return raw.replace(/^---\r?\n[\s\S]*?\r?\n---\r?\n/, '')
}

/** 面板服务在 profile 里只有一个实例，供 client 半取链接 */
const PANEL = Symbol.for('cardo.invest.panel')

export function apply(ctx) {
  ctx.skills.register({
    name: 'cardo-invest',
    description: 'Cardo Invest 投资决策流水线：财务参数、匡算与财务评价、三方案比选、建议书成文。',
    whenToUse: '用户要基于《财务参数.xlsx》产出《项目投资决策建议书》（匡算、财务评价、三方案比选、10 章成文）时使用。',
    source: 'custom',
    content: skillBody(readFileSync(join(skillDir, 'SKILL.md'), 'utf8')),
    resourceBase: { kind: 'directory', path: skillDir },
  })

  // 面板：只监听 127.0.0.1。起不来不影响 skill，只是没有前端入口。
  ctx.effect(async () => {
    const panel = new PanelServer({ pkgName: 'cardo-invest', label: 'Cardo 投资决策' })
    try {
      await panel.start()
      globalThis[PANEL] = panel
      ctx.logger?.info?.(`[cardo-invest] 面板已启动：${panel.origin()}`)
    } catch (error) {
      ctx.logger?.warn?.(`[cardo-invest] 面板未能启动：${error?.message ?? error}`)
    }
    return async () => {
      if (globalThis[PANEL] === panel) globalThis[PANEL] = undefined
      await panel.stop()
    }
  }, 'cardo-invest: panel')
  // ---- slash 命令（2026-12-27 纠正分工）----
  //   /cardo-invest       → 跑流水线，不带前端、不弹卡片
  //   /cardo-invest-panel → 打开前端面板，弹卡片带令牌链接
  // 股东原话：「/cardo-invest 不应该是不带前端的么?怎么是带卡片的呀」
  ctx.effect(() => ctx.commands.register({
    name: 'cardo-invest',
    description: '投资决策流水线：按工作区跑 开工.py，产出投资决策建议书。不带前端。',
    input: { hint: '工作区目录（可留空）', attachments: false },
    handler: async (invocation) => {
      const ws = String(invocation?.rawInput ?? '').trim()
      if (!ws) {
        return {
          kind: 'error',
          text: [
            '请带上工作区目录。例如：',
            '',
            '```',
            '/cardo-invest D:\\TCEnterprise\\CSCCCardo\\work\\某项目',
            '```',
            '',
            '不带路径就跑，会把不该动的地方当成工作区（会新建 6 个目录、2 个文件）。',
            '想用图形界面，请用 `/cardo-invest-panel`。',
          ].join('\n'),
        }
      }
      // 直接 spawn 开工.py —— 不弹卡片、不走前端
      const { existsSync, statSync } = await import('node:fs')
      const { spawn } = await import('node:child_process')
      const { join, resolve } = await import('node:path')
      const abs = resolve(ws)
      if (!existsSync(abs)) {
        return { kind: 'error', text: `工作区不存在：${abs}` }
      }
      if (!statSync(abs).isDirectory()) {
        return { kind: 'error', text: `工作区必须是目录：${abs}` }
      }
      const script = join(skillDir, '开工.py')
      if (!existsSync(script)) {
        return { kind: 'error', text: `找不到 ${script}` }
      }
      const out = await new Promise((done) => {
        const child = spawn('python', [script, '--workspace', abs, '--no-install'], {
          cwd: abs,
          env: { ...process.env, PYTHONIOENCODING: 'utf-8', PYTHONUNBUFFERED: '1' },
          windowsHide: true,
        })
        let buf = ''
        child.stdout.setEncoding('utf8')
        child.stderr.setEncoding('utf8')
        child.stdout.on('data', (c) => { buf += c })
        child.stderr.on('data', (c) => { buf += c })
        child.on('error', (e) => done({ code: -1, buf: String(e?.message ?? e) }))
        child.on('close', (code) => done({ code, buf }))
      })
      // 只回最后 30 行，别把整屏日志倒进对话
      const tail = out.buf.trim().split(/\r?\n/).slice(-30).join('\n')
      const ok = out.code === 0
      return {
        kind: ok ? 'success' : 'error',
        text: [
          ok
            ? '投资决策流水线跑完（不走前端）。'
            : `投资决策流水线退出码 ${out.code}（3 = 缺料，补料后重跑即可）。`,
          '',
          '```',
          tail,
          '```',
          '',
          `成果在 \`${abs}\\成果文件\`。想用图形界面：\`/cardo-invest-panel\``,
        ].join('\n'),
      }
    },
  }), 'cardo-invest: command')

  ctx.effect(() => ctx.commands.register({
    name: 'cardo-invest-panel',
    description: '打开投资决策前端面板（只监听 127.0.0.1，链接 15 分钟内有效）',
    handler: async () => {
      const panel = globalThis[PANEL]
      if (panel === undefined) {
        return {
          kind: 'error',
          text: '投资决策 面板未启动（多半是端口被占）。请重启 DSH；'
            + '急用可直接用 `/cardo-invest` 走命令行流水线。',
        }
      }
      const link = panel.issue()
      return {
        kind: 'success',
        text: [
          '投资决策 面板已生成（15 分钟内有效）：',
          '',
          '[打开 投资决策 面板](' + link + ')',
          '',
          '令牌只用于本次面板会话，不会被记录或转发。',
        ].join('\n'),
      }
    },
  }), 'cardo-invest-panel: command')

}
