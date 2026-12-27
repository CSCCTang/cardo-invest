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
  // ---- slash 命令：/pkgname 打开面板（照 tcsensen）----
  ctx.effect(() => ctx.commands.register({
    name: 'cardo-invest',
    description: '打开 投资决策 前端面板（只监听 127.0.0.1，链接 15 分钟内有效）',
    handler: async () => {
      const panel = globalThis[PANEL]
      if (panel === undefined) {
        return { kind: 'error', text: '投资决策 面板未启动（可能是端口占用）。插件本身可用，请用 skill 直接跑流水线。' }
      }
      const link = panel.issue()
      return {
        kind: 'success',
        text: [
          '投资决策 面板已生成（15 分钟内有效）：',
          '',
          `[打开 投资决策 面板](${link})`,
          '',
          '令牌只用于本次面板会话，不会被记录或转发。',
        ].join('\n'),
      }
    },
  }), 'cardo-invest: command')

}
