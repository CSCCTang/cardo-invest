// cardo-invest 的 Host 半：注册 skill + 起面板服务。
// 依据《dsh 插件开发标准（现行版）》5.1、6.1，以及 tcsensen 已验证的 panel 做法。
import { readFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'

import { PanelServer } from './panel/server.js'

export const name = 'cardo-invest'
export const inject = ['skills']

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
}
