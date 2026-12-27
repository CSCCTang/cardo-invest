/**
 * cardo-invest 的浏览器半边：把命令结果渲染成一张「打开面板」的按钮卡片，
 * 而不是让用户从一堆文本里自己找链接。
 *
 * 面板本身是 Host 起的独立页（只监听 127.0.0.1，令牌 15 分钟），
 * 这里只负责给出入口。DSH 规范禁止把 Host 的 HTML 塞进 iframe，
 * 但允许独立页在新标签页打开 —— 本文件走后者。
 */
window.__ModuleLoader__.load({
  id: 'cardo-invest',
  factory(require) {
    const React = require('react')
    const h = React.createElement
    const NS = 'cardo-invest'

    const zh = {
      open: '打开投资决策面板',
      creating: '正在生成安全链接…',
      failed: '生成失败，请重新输入 /cardo-invest',
      notReady: '面板服务没起来（多半是端口被占）。请重启 DSH；急用可直接让我用 skill 跑流水线。',
      hint: '仅本机 127.0.0.1 · 15 分钟内有效',
      title: 'Cardo 投资决策',
    }
    const en = {
      open: 'Open invest panel',
      creating: 'Creating a secure link…',
      failed: 'Could not create the link. Run /cardo-invest again.',
      notReady: 'Panel service is down (likely a port conflict). Restart DSH, or ask the agent to run the pipeline directly.',
      hint: 'Loopback only · valid for 15 minutes',
      title: 'Cardo Invest',
    }

    function PanelCommand({ node, t }) {
      const text = typeof node?.outcome?.text === 'string' ? node.outcome.text : ''
      const match = /(https?:\/\/127\.0\.0\.1:\d+\/panel#[A-Za-z0-9_-]+)/.exec(text)
      const running = node?.outcome === null
      const failed = node?.outcome?.kind === 'error'
      // 2026-12-27 P2-1：面板没起来时，再输一次命令也起不来 —— 不能让人无效循环
      const notReady = text.includes('面板未启动')
      const message = running
        ? t('creating')
        : notReady
          ? t('notReady')
          : failed
            ? t('failed')
            : t('hint')
      return h('div', {
        style: {
          display: 'flex',
          alignItems: 'center',
          gap: '12px',
          padding: '11px 12px',
          border: '1px solid var(--dsw-alias-border-secondary, rgba(127,127,127,.28))',
          borderRadius: '12px',
          background: 'var(--dsw-alias-bg-secondary, rgba(127,127,127,.08))',
          color: 'inherit',
        },
      }, [
        h('div', {
          key: 'mark',
          'aria-hidden': true,
          style: {
            width: '30px',
            height: '30px',
            borderRadius: '9px',
            display: 'grid',
            placeItems: 'center',
            background: 'var(--dsw-alias-accent-primary, #0f766e)',
            color: 'var(--dsw-alias-text-on-accent, #fff)',
            fontSize: '11px',
            fontWeight: 800,
            flex: 'none',
          },
        }, '投'),
        h('div', { key: 'copy', style: { minWidth: 0, flex: '1' } }, [
          h('div', { key: 'title', style: { fontWeight: 650, lineHeight: 1.3 } }, t('title')),
          h('div', {
            key: 'hint',
            style: { opacity: .72, fontSize: '12px', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' },
          }, message),
        ]),
        match === null
          ? null
          : h('a', {
            key: 'open',
            href: match[1],
            target: '_blank',
            rel: 'noreferrer noopener',
            style: {
              flex: 'none',
              padding: '8px 12px',
              borderRadius: '9px',
              background: 'var(--dsw-alias-accent-primary, #0f766e)',
              color: 'var(--dsw-alias-text-on-accent, #fff)',
              fontWeight: 650,
              textDecoration: 'none',
              fontSize: '13px',
            },
          }, t('open')),
      ])
    }

    // 任何一步出错都不能把整个 slot 弄崩（崩了宿主会整块空白）
    function guarded(work) {
      try {
        return work()
      } catch (error) {
        console.error('[cardo-invest] client contribution failed', error)
        return () => {}
      }
    }

    return {
      name: 'cardo-invest-client',
      inject: ['slots', 'locale'],
      apply(ctx) {
        guarded(() => {
          ctx.effect(() => ctx.locale.register(NS, { zh, en }), 'cardo-invest: dictionaries')
        })
        const t = ctx.locale.bind(NS)
        guarded(() => {
          ctx.slots.inject('conversation.chat.commandview', () =>
            ctx.slots.register({
              name: 'conversation.chat.commandview',
              key: 'cardo-invest',
              locale: NS,
              inject: () => ({ t }),
            }, PanelCommand))
        })
      },
    }
  },
})
