window.__ModuleLoader__.load({
  id: '@local/endnote-helper',
  factory(require) {
    const React = require('react')
    const h = React.createElement
    const { useState, useEffect, useRef, useCallback } = React
    const API = '/endnote-helper/api'
    const STYLE_CHOICES = ['Numbered', 'Vancouver']
    const storageKey = 'endnote-helper.ui.v1'
    const guideDismissedKey = 'endnote-helper.guide.v1.dismissed'

    function apiPath(path) {
      const relative = String(path).replace(/^\/+/, '')
      if (typeof document === 'undefined') return '/' + relative
      const resolved = new URL(relative, document.baseURI)
      return resolved.pathname + resolved.search
    }

    const css = `
      .enh-root { box-sizing: border-box; width: 100%; margin: 0; padding: 16px 24px 40px; color: inherit; font: 14px/1.55 system-ui, -apple-system, "Segoe UI", "Microsoft YaHei", sans-serif; overflow-y: auto; overflow-x: hidden; scrollbar-gutter: stable; }
      .enh-card { border: 1px solid rgba(128,128,128,.28); border-radius: 14px; padding: 22px 24px; background: color-mix(in srgb, Canvas 90%, transparent); box-shadow: 0 8px 30px rgba(0,0,0,.06); }
      .enh-title { margin: 0 0 4px; font-size: 21px; font-weight: 650; letter-spacing: .01em; }
      .enh-sub { margin: 0 0 20px; opacity: .72; }
      .enh-row { margin: 16px 0; }
      .enh-label { display: block; font-weight: 600; margin-bottom: 6px; }
      .enh-hint { opacity: .68; font-size: 12px; margin-top: 4px; }
      .enh-line { display: flex; gap: 8px; align-items: center; flex-wrap: wrap; }
      .enh-input, .enh-area { box-sizing: border-box; flex: 1 1 360px; min-width: 0; padding: 8px 10px; color: inherit; background: transparent; border: 1px solid rgba(128,128,128,.42); border-radius: 8px; font: inherit; outline: none; }
      .enh-input:focus, .enh-area:focus { border-color: rgba(70,120,220,.85); box-shadow: 0 0 0 2px rgba(70,120,220,.15); }
      .enh-area { width: 100%; min-height: 66px; resize: vertical; }
      .enh-btn { border: 1px solid rgba(128,128,128,.4); border-radius: 8px; background: transparent; color: inherit; font: inherit; padding: 7px 12px; cursor: pointer; white-space: nowrap; }
      .enh-btn:hover:not(:disabled) { background: rgba(128,128,128,.12); }
      .enh-btn.primary { background: #285fa8; border-color: #285fa8; color: #fff; font-weight: 600; }
      .enh-btn.primary:hover:not(:disabled) { background: #1f4e91; }
      .enh-btn:disabled { opacity: .45; cursor: not-allowed; }
      .enh-file { font-size: 12px; max-width: 270px; }
      .enh-suggest { display: flex; gap: 6px; margin-top: 6px; flex-wrap: wrap; }
      .enh-chip { border: 1px solid rgba(128,128,128,.35); background: rgba(128,128,128,.06); border-radius: 999px; padding: 3px 10px; cursor: pointer; color: inherit; font-size: 12px; }
      .enh-chip:hover { background: rgba(128,128,128,.18); }
      .enh-box { border: 1px solid rgba(128,128,128,.25); border-radius: 10px; padding: 14px; margin-top: 8px; }
      .enh-ens { border-color: rgba(40,95,168,.38); background: rgba(40,95,168,.04); }
      .enh-ok { color: #19764a; } .enh-warn { color: #9a6100; } .enh-err { color: #b42318; }
      .enh-mono { font-family: ui-monospace, SFMono-Regular, Consolas, monospace; font-size: 12px; overflow-wrap: anywhere; }
      .enh-sep { border: 0; border-top: 1px solid rgba(128,128,128,.2); margin: 22px 0 16px; }
      .enh-actions { display: flex; gap: 10px; align-items: center; flex-wrap: wrap; margin-top: 20px; }
      .enh-foot { margin-top: 14px; opacity: .68; font-size: 12px; }
      .enh-usage { margin-top: 14px; padding-top: 10px; border-top: 1px dashed rgba(128,128,128,.25); font-size: 12px; opacity: .76; display: flex; justify-content: space-between; gap: 12px; flex-wrap: wrap; }
      .enh-list { margin: 6px 0 0; padding-left: 18px; }
      .enh-badge { display: inline-block; font-size: 12px; padding: 1px 8px; border-radius: 999px; background: rgba(128,128,128,.14); margin-right: 6px; }
      .enh-disclaimer { font-size: 12px; line-height: 1.6; opacity: .82; margin: 0; }
      .enh-title-row { display: flex; align-items: center; justify-content: space-between; gap: 12px; flex-wrap: wrap; }
      .enh-title-row .enh-title { margin: 0; }
      .enh-help-btn { padding: 4px 11px; font-size: 12px; border-radius: 999px; }
      .enh-modal-backdrop { position: fixed; inset: 0; z-index: 1200; display: flex; align-items: center; justify-content: center; padding: 22px; background: rgba(0, 0, 0, .42); }
      .enh-modal { box-sizing: border-box; width: min(680px, 100%); max-height: 86vh; overflow-y: auto; padding: 22px 24px; color: CanvasText; background: Canvas; border: 1px solid rgba(128,128,128,.4); border-radius: 14px; box-shadow: 0 24px 80px rgba(0,0,0,.35); font: 14px/1.65 system-ui, -apple-system, "Segoe UI", "Microsoft YaHei", sans-serif; }
      .enh-modal h2 { margin: 0 0 10px; font-size: 19px; }
      .enh-modal h3 { margin: 16px 0 4px; font-size: 14px; }
      .enh-modal ul { margin: 4px 0; padding-left: 20px; }
      .enh-modal-actions { display: flex; justify-content: flex-end; gap: 8px; flex-wrap: wrap; margin-top: 18px; padding-top: 14px; border-top: 1px solid rgba(128,128,128,.25); }
    `

    async function post(payload) {
      const res = await fetch(apiPath(API), {
        method: 'POST',
        headers: { 'content-type': 'application/json' },
        body: JSON.stringify(payload),
      })
      let body = null
      try { body = await res.json() } catch { /* ignore */ }
      if (!res.ok || !body || body.ok === false) {
        const message = (body && (body.error || body.message)) || `请求失败（HTTP ${res.status}）`
        throw new Error(String(message))
      }
      return body
    }

    async function fileToBase64(file) {
      const buffer = await file.arrayBuffer()
      const bytes = new Uint8Array(buffer)
      let binary = ''
      const chunk = 0x8000
      for (let offset = 0; offset < bytes.length; offset += chunk) {
        binary += String.fromCharCode.apply(null, bytes.subarray(offset, offset + chunk))
      }
      return btoa(binary)
    }

    function baseName(value) {
      if (!value) return ''
      const cleaned = String(value).replace(/[\\/]+$/, '')
      return cleaned.split(/[\\/]/).pop() || cleaned
    }

    function StyleIcon(props) {
      return h('svg', { width: props.size || 22, height: props.size || 22, viewBox: '0 0 24 24', fill: 'none', stroke: 'currentColor', strokeWidth: 1.7, strokeLinecap: 'round', strokeLinejoin: 'round', 'aria-hidden': true },
        h('path', { d: 'M5 4.5h10.5a2 2 0 0 1 2 2V20H7a2 2 0 0 1-2-2z' }),
        h('path', { d: 'M5 17.5c0-1.3 1-2.3 2.3-2.3H17.5' }),
        h('path', { d: 'M15.5 8.2v5.3M12.9 10.8h5.2' })
      )
    }

    function formatNumber(value) {
      const n = Number(value || 0)
      if (!Number.isFinite(n)) return '0'
      if (Math.abs(n) >= 1e8) return (n / 1e8).toFixed(2) + ' 亿'
      if (Math.abs(n) >= 1e4) return (n / 1e4).toFixed(2) + ' 万'
      return Math.round(n).toLocaleString()
    }

    function usageSummary(payload) {
      if (!payload || !payload.stats) return null
      const total = payload.stats.total || {}
      const day = payload.stats.byDay && Object.values(payload.stats.byDay)[0] || {}
      const make = (entry) => ({
        tokens: Number(entry.input || 0) + Number(entry.output || 0),
        input: entry.input || 0,
        output: entry.output || 0,
        cost: Number(entry.cost || 0),
      })
      return { today: make(day), total: make(total) }
    }

    function Panel() {
      const saved = (() => { try { return JSON.parse(localStorage.getItem(storageKey) || '{}') } catch { return {} } })()
      const [paperPath, setPaperPath] = useState(saved.paperPath || '')
      const [requirement, setRequirement] = useState(saved.requirement || '')
      const [libraryPath, setLibraryPath] = useState(saved.libraryPath || '')
      const [ensPath, setEnsPath] = useState('')
      const [ensInfo, setEnsInfo] = useState(null)
      const [other, setOther] = useState('')
      const [formatText, setFormatText] = useState(saved.formatText || '')
      const [showFormatChoices, setShowFormatChoices] = useState(false)
      const [resolution, setResolution] = useState(null)
      const [busy, setBusy] = useState('')
      const [message, setMessage] = useState(null)
      const [job, setJob] = useState(null)
      const [result, setResult] = useState(null)
      const [usage, setUsage] = useState(null)
      const [paperPicked, setPaperPicked] = useState('')
      const [requirementPicked, setRequirementPicked] = useState('')
      const [ensPicked, setEnsPicked] = useState('')
      const [storage, setStorage] = useState({ aggregateLibraryPath: '', archiveRoot: '' })
      const [storageBusy, setStorageBusy] = useState(false)
      const [storageMessage, setStorageMessage] = useState(null)
      const [panelHeight, setPanelHeight] = useState(null)
      const [guideOpen, setGuideOpen] = useState(false)
      const pollRef = useRef(null)
      const rootRef = useRef(null)

      useEffect(() => {
        const current = { paperPath, requirement, libraryPath, formatText }
        try { localStorage.setItem(storageKey, JSON.stringify(current)) } catch {}
      }, [paperPath, requirement, libraryPath, formatText])

      useEffect(() => {
        let active = true
        const load = () => fetch(apiPath('/usage-billing?view=dock'), { cache: 'no-store' })
          .then(r => r.ok ? r.json() : null).then(json => { if (active) setUsage(usageSummary(json)) })
          .catch(() => {})
        load()
        const timer = setInterval(load, 15000)
        return () => { active = false; clearInterval(timer) }
      }, [])

      useEffect(() => {
        let dismissed = false
        try { dismissed = localStorage.getItem(guideDismissedKey) === '1' } catch {}
        if (!dismissed) setGuideOpen(true)
      }, [])

      useEffect(() => {
        if (!guideOpen) return undefined
        const onKey = (event) => { if (event.key === 'Escape') setGuideOpen(false) }
        window.addEventListener('keydown', onKey)
        return () => window.removeEventListener('keydown', onKey)
      }, [guideOpen])

      useEffect(() => {
        let active = true
        post({ op: 'get_settings' }).then(res => {
          if (!active) return
          setStorage({
            aggregateLibraryPath: res.settings.aggregateLibraryPath || '',
            archiveRoot: res.settings.archiveRoot || '',
          })
          setLibraryPath(res.settings.endnoteLibraryPath || '')
        }).catch(() => {})
        return () => { active = false }
      }, [])

      useEffect(() => () => { if (pollRef.current) clearInterval(pollRef.current) }, [])

      useEffect(() => {
        const measure = () => {
          const element = rootRef.current
          if (!element) return
          const top = element.getBoundingClientRect().top
          setPanelHeight(Math.max(260, Math.floor(window.innerHeight - top - 8)))
        }
        measure()
        window.addEventListener('resize', measure)
        const frame = requestAnimationFrame(measure)
        return () => {
          cancelAnimationFrame(frame)
          window.removeEventListener('resize', measure)
        }
      }, [])

      const upload = useCallback(async (file, onDone) => {
        if (!file) return
        setBusy('upload')
        setMessage(null)
        try {
          const dataBase64 = await fileToBase64(file)
          const res = await post({ op: 'upload', name: file.name, dataBase64 })
          onDone(res.path, res.name || file.name)
        } catch (error) {
          setMessage({ kind: 'err', text: error.message || String(error) })
        } finally {
          setBusy('')
        }
      }, [])

      const resolveStyle = useCallback(async () => {
        if (!requirement.trim()) {
          setMessage({ kind: 'err', text: '请先填写期刊要求的网址或上传要求文件。' })
          return
        }
        setBusy('resolve')
        setMessage(null)
        setResolution(null)
        setEnsInfo(null)
        setEnsPath('')
        try {
          const res = await post({
            op: 'resolve_style',
            requirement: requirement.trim(),
            paperPath: paperPath.trim(),
            otherRequirements: other.trim(),
          })
          setResolution(res)
          if (res.officialEns) {
            setEnsInfo(res.officialEns)
            setFormatText(res.officialEns.name.replace(/\.ens$/i, ''))
          } else {
            // No official .ens: require an explicit user choice.  A style name
            // merely mentioned in the requirements is a suggestion, not a
            // substitute for that confirmation.
            setFormatText('')
          }
          setMessage({ kind: res.officialEns ? 'ok' : 'warn', text: res.message || (res.officialEns ? '已获取官方 .ens 样式。' : '未获取到官方 .ens；请上传 .ens 或强制选择 Numbered / Vancouver。') })
        } catch (error) {
          setMessage({ kind: 'err', text: error.message || String(error) })
        } finally {
          setBusy('')
        }
      }, [requirement, paperPath, other])

      const startJob = useCallback(async () => {
        if (!paperPath.trim()) {
          setMessage({ kind: 'err', text: '请先选择论文文件。' })
          return
        }
        if (!libraryPath.trim()) {
          setMessage({ kind: 'err', text: '请填写 EndNote 库路径（.enl，需有同名 .Data 文件夹）。' })
          return
        }
        const style = (ensInfo && ensInfo.path) || ensPath || formatText.trim()
        if (!style) {
          setMessage({ kind: 'err', text: '请上传 .ens，或从 Numbered / Vancouver 中选择一个输出样式。' })
          return
        }
        setBusy('run')
        setMessage(null)
        setResult(null)
        setJob({ status: 'starting' })
        try {
          const res = await post({
            op: 'run',
            documentPath: paperPath.trim(),
            libraryPath: libraryPath.trim(),
            style,
            styleIsEns: Boolean((ensInfo && ensInfo.path) || ensPath),
            requirement: requirement.trim(),
            otherRequirements: other.trim(),
            paperLabel: baseName(paperPath),
          })
          setJob({ status: 'running', id: res.jobId })
          if (pollRef.current) clearInterval(pollRef.current)
          pollRef.current = setInterval(async () => {
            try {
              const status = await post({ op: 'status', jobId: res.jobId })
              setJob(status.job)
              if (status.job.status === 'done') {
                clearInterval(pollRef.current); pollRef.current = null
                setResult(status.job.result || null)
                setBusy('')
              } else if (status.job.status === 'error') {
                clearInterval(pollRef.current); pollRef.current = null
                setMessage({ kind: 'err', text: status.job.error || '原生转换失败' })
                setBusy('')
              }
            } catch (error) {
              clearInterval(pollRef.current); pollRef.current = null
              setMessage({ kind: 'err', text: error.message || String(error) })
              setBusy('')
            }
          }, 1500)
        } catch (error) {
          setJob(null); setBusy('')
          setMessage({ kind: 'err', text: error.message || String(error) })
        }
      }, [paperPath, libraryPath, ensInfo, ensPath, formatText, requirement, other])

      const saveStorage = useCallback(async () => {
        setStorageBusy(true)
        setStorageMessage(null)
        try {
          const res = await post({
            op: 'save_settings',
            settings: {
              endnoteLibraryPath: libraryPath.trim(),
              aggregateLibraryPath: storage.aggregateLibraryPath.trim(),
              archiveRoot: storage.archiveRoot.trim(),
            },
          })
          setStorage({
            aggregateLibraryPath: res.settings.aggregateLibraryPath || '',
            archiveRoot: res.settings.archiveRoot || '',
          })
          setLibraryPath(res.settings.endnoteLibraryPath || '')
          setStorageMessage({ kind: 'ok', text: '存储位置已保存。' + (res.createdAggregate ? ' 已把现有汇总库复制到新位置。' : '') })
        } catch (error) {
          setStorageMessage({ kind: 'err', text: error.message || String(error) })
        } finally {
          setStorageBusy(false)
        }
      }, [libraryPath, storage])

      const showEnsRow = Boolean(resolution || ensPath || ensInfo)
      const officialName = ensInfo ? ensInfo.name : ''
      const chosenEns = ensPath || ''
      const dismissGuide = () => {
        try { localStorage.setItem(guideDismissedKey, '1') } catch {}
        setGuideOpen(false)
      }

      return h('div', { className: 'enh-root', ref: rootRef, style: panelHeight ? { height: panelHeight + 'px' } : undefined },
        h('style', null, css),
        h('div', { className: 'enh-card' },
          h('div', { className: 'enh-title-row' },
            h('h1', { className: 'enh-title' }, 'EndNote 辅助'),
            h('button', { className: 'enh-btn enh-help-btn', type: 'button', onClick: () => setGuideOpen(true) }, '使用说明')
          ),
          h('p', { className: 'enh-sub' }, '读取期刊要求并检索样式，转换批注引用，再由 EndNote 原生重排与生成参考文献。'),

          h('div', { className: 'enh-row' },
            h('label', { className: 'enh-label' }, '1. 论文（.docx）'),
            h('div', { className: 'enh-line' },
              h('input', { className: 'enh-input', value: paperPath, onChange: e => setPaperPath(e.target.value), placeholder: '论文绝对路径，或右侧选择文件', 'aria-label': '论文路径' }),
              h('input', { className: 'enh-file', type: 'file', accept: '.docx', onChange: e => upload(e.target.files[0], (p, n) => { setPaperPath(p); setPaperPicked(n) }) })
            ),
            paperPicked ? h('div', { className: 'enh-hint' }, '已选择：' + paperPicked) : null
          ),

          h('div', { className: 'enh-row' },
            h('label', { className: 'enh-label' }, '2. 期刊要求（网址或文件）'),
            h('div', { className: 'enh-line' },
              h('input', { className: 'enh-input', value: requirement, onChange: e => setRequirement(e.target.value), placeholder: 'https://… 或要求文件的绝对路径', 'aria-label': '期刊要求' }),
              h('input', { className: 'enh-file', type: 'file', accept: '.pdf,.docx,.txt,.html,.htm,.md', onChange: e => upload(e.target.files[0], (p, n) => { setRequirement(p); setRequirementPicked(n) }) }),
              h('button', { className: 'enh-btn', type: 'button', onClick: resolveStyle, disabled: busy === 'resolve' || busy === 'run' }, busy === 'resolve' ? '读取中…' : '读取要求并检索样式')
            ),
            requirementPicked ? h('div', { className: 'enh-hint' }, '已选择：' + requirementPicked) : null,
            resolution ? h('div', { className: 'enh-hint' },
              resolution.journalName ? '识别期刊：' + resolution.journalName + ' · ' : '',
              resolution.message || (resolution.officialEns ? '已获取官方 .ens' : '未获取到官方 .ens'),
              resolution.styleName ? '（要求文本提到 ' + resolution.styleName + '，请点击下方样式确认）' : ''
            ) : null,
            resolution && resolution.candidateUrl ? h('div', { className: 'enh-hint' },
              '候选 .ens 链接（下载后可在第三排上传）：',
              h('a', { href: resolution.candidateUrl, target: '_blank', rel: 'noreferrer', style: { color: 'inherit', overflowWrap: 'anywhere' } }, resolution.candidateUrl)
            ) : null
          ),

          showEnsRow ? h('div', { className: 'enh-row' },
            h('label', { className: 'enh-label' }, '3. EndNote 输出样式（.ens）'),
            h('div', { className: 'enh-box enh-ens' },
              ensInfo
                ? h('div', null,
                    h('div', { className: 'enh-ok' }, '已获取官方 .ens：' + (ensInfo.name || '样式文件')),
                    ensInfo.url ? h('div', { className: 'enh-hint' }, '来源：' + ensInfo.url) : null,
                    h('div', { className: 'enh-hint' }, '将优先使用该官方样式；如需换样式，可在下方上传 .ens。')
                  )
                : h('div', null,
                    h('div', { className: 'enh-warn' }, '未获取到官方 .ens。请上传 .ens，或在下方强制选择 Numbered / Vancouver。')
                  ),
              h('div', { className: 'enh-line', style: { marginTop: '8px' } },
                h('input', { className: 'enh-file', type: 'file', accept: '.ens', onChange: e => upload(e.target.files[0], (p, n) => { setEnsPath(p); setEnsPicked(n); setEnsInfo(null); setFormatText(n.replace(/\.ens$/i, '')) }) }),
                ensPicked || chosenEns ? h('span', { className: 'enh-hint' }, '已选：' + (ensPicked || baseName(chosenEns))) : null
              )
            )
          ) : null,

          h('div', { className: 'enh-row' },
            h('label', { className: 'enh-label' }, '4. 格式要求（可选）'),
            h('div', { className: 'enh-line' },
              h('input', {
                className: 'enh-input',
                value: formatText,
                onFocus: () => setShowFormatChoices(true),
                onChange: e => setFormatText(e.target.value),
                placeholder: officialName ? ('已使用官方样式：' + officialName.replace(/\.ens$/i, '')) : '例如 Numbered / Vancouver',
                'aria-label': '格式要求',
              })
            ),
            h('div', { className: 'enh-suggest' },
              STYLE_CHOICES.map(name => h('button', {
                key: name, type: 'button', className: 'enh-chip',
                onClick: () => { setFormatText(name); setShowFormatChoices(false); setEnsInfo(null); setEnsPath(''); setEnsPicked('') },
                title: '填入内置样式名',
              }, name))
            ),
            h('div', { className: 'enh-hint' }, '不填时必须从 Numbered / Vancouver 中选一个；官方 .ens 可用时以期刊样式为准。')
          ),

          h('div', { className: 'enh-row' },
            h('label', { className: 'enh-label' }, '其他要求（可选）'),
            h('textarea', { className: 'enh-area', value: other, onChange: e => setOther(e.target.value), placeholder: '仅作为要求读取/期刊检索的补充参考；不会绕过官方 .ens。' })
          ),

          h('div', { className: 'enh-row' },
            h('label', { className: 'enh-label' }, '存储位置'),
            h('div', { className: 'enh-hint', style: { marginBottom: '8px' } }, '可自行选择 EndNote 数据位置（只读源库）、汇总库位置（成功后自动入库）和论文任务归档根目录。'),
            h('div', { className: 'enh-hint' }, 'EndNote 数据位置（.enl，需有同名 .Data）'),
            h('input', { className: 'enh-input', style: { width: '100%' }, value: libraryPath, onChange: e => setLibraryPath(e.target.value), placeholder: '……\\My EndNote Library.enl', 'aria-label': 'EndNote 数据位置' }),
            h('div', { className: 'enh-hint', style: { marginTop: '8px' } }, '汇总库位置（.enl；自动入库目标）'),
            h('input', { className: 'enh-input', style: { width: '100%' }, value: storage.aggregateLibraryPath, onChange: e => setStorage({ ...storage, aggregateLibraryPath: e.target.value }), placeholder: '……\\EndNote汇总库.enl', 'aria-label': '汇总库位置' }),
            h('div', { className: 'enh-hint', style: { marginTop: '8px' } }, '论文任务归档根目录'),
            h('input', { className: 'enh-input', style: { width: '100%' }, value: storage.archiveRoot, onChange: e => setStorage({ ...storage, archiveRoot: e.target.value }), placeholder: '……\\endnotes汇总库', 'aria-label': '论文任务归档根目录' }),
            h('div', { className: 'enh-line', style: { marginTop: '8px' } },
              h('button', { className: 'enh-btn', type: 'button', onClick: saveStorage, disabled: storageBusy === true || busy === 'run' }, storageBusy ? '保存中…' : '保存存储位置'),
              h('span', { className: 'enh-hint' }, '修改后需点保存；若汇总库填的是新位置，会把当前汇总库复制过去作为种子。')
            ),
            storageMessage ? h('div', { style: { marginTop: '8px' }, className: storageMessage.kind === 'err' ? 'enh-err' : 'enh-ok' }, storageMessage.text) : null
          ),

          h('hr', { className: 'enh-sep' }),
          h('p', { className: 'enh-disclaimer' },
            '本插件允许使用批注插入引文，但不保证批注内容正确，也不保证所有批注都是引文；只有同时包含作者、文献题名、期刊名、DOI 且核对通过的批注才会被处理，其余批注保持原样。请提交前人工复核。'
          ),

          h('div', { className: 'enh-actions' },
            h('button', { className: 'enh-btn primary', type: 'button', disabled: busy === 'run' || busy === 'resolve', onClick: startJob },
              busy === 'run' ? 'EndNote 正在转换…' : '生成原生 EndNote 稿'),
            h('span', { className: 'enh-hint' }, '会启动 Word/EndNote；请先保存并关闭已有的 Word、EndNote 窗口。')
          ),
          message ? h('div', { style: { marginTop: '12px' }, className: message.kind === 'err' ? 'enh-err' : message.kind === 'ok' ? 'enh-ok' : 'enh-warn' }, message.text) : null,
          job && job.status !== 'done' ? h('div', { className: 'enh-hint', style: { marginTop: '8px' } }, '任务状态：' + job.status + (job.message ? ' — ' + job.message : '')) : null,
          result ? h('div', { className: 'enh-box', style: { marginTop: '14px' } },
            h('div', { className: 'enh-label' }, '原生稿已生成'),
            result.outputs && result.outputs.directory ? h('div', { className: 'enh-hint' }, '任务文件夹：' + result.outputs.directory) : null,
            h('div', { className: 'enh-mono' }, result.native_docx || (result.native && result.native.native_docx) || ''),
            result.native_library_zip || (result.native && result.native.native_library_zip) ? h('div', { className: 'enh-hint' }, '隔离库：' + (result.native_library_zip || result.native.native_library_zip)) : null,
            result.native && result.native.unused_references !== undefined ? h('div', { className: 'enh-hint' }, '未引用文献：' + result.native.unused_references + ' 条，已记录在隔离库副本备注与 unused-references 清单。') : null,
            result.aggregate
              ? (result.aggregate.ok
                ? h('div', { className: 'enh-ok' }, '已自动入库：新增 ' + (result.aggregate.added || []).length + ' 条，已存在跳过 ' + (result.aggregate.duplicates || []).length + ' 条；汇总库现有 ' + result.aggregate.after_records + ' 条。')
                : h('div', { className: 'enh-warn' }, '自动入库失败：' + (result.aggregate.error || '未知错误')))
              : null,
            result.report_md ? h('div', { className: 'enh-hint' }, '报告：' + result.report_md) : null
          ) : null,

          h('div', { className: 'enh-usage' },
            h('span', null, usage
              ? 'DSH Token 用量：今日 ' + formatNumber(usage.today.tokens) + ' tokens · 累计 ' + formatNumber(usage.total.tokens) + ' tokens' + (usage.total.cost ? ' · ¥' + usage.total.cost.toFixed(2) : '')
              : 'DSH Token 用量：未检测到用量统计插件'),
            h('span', null, '统计来自 dsh-usage-billing 的本机数据显示；不额外调用大模型。')
          )
        ),
        guideOpen ? h('div', {
          className: 'enh-modal-backdrop',
          onMouseDown: (event) => { if (event.target === event.currentTarget) setGuideOpen(false) },
        },
          h('div', { className: 'enh-modal', role: 'dialog', 'aria-modal': 'true', 'aria-label': 'EndNote 辅助使用说明' },
            h('h2', null, 'EndNote 辅助 · 使用说明'),
            h('p', null, '按以下顺序操作：'),
            h('ol', { style: { margin: '4px 0', paddingLeft: '20px' } },
              h('li', null, '第 1 行选择论文（.docx），可填写绝对路径或点击“选择文件”。'),
              h('li', null, '第 2 行填写期刊要求网址或上传要求文件；点击“读取要求并检索样式”。如果有官方 .ens，会尝试下载；未获取时需上传 .ens 或明确点击 Numbered / Vancouver。'),
              h('li', null, '第 4 行格式要求只可选 Numbered / Vancouver；官方 .ens 可用时优先。'),
              h('li', null, '在“存储位置”选择 EndNote 数据位置、汇总库位置和论文归档根目录，然后点“保存存储位置”。'),
              h('li', null, '“其他要求”仅用于要求读取与检索，不会用于生成 .ens。'),
              h('li', null, '点击“生成原生 EndNote 稿”。程序会新建日期-论文名任务目录，并在成功后自动将引用加入汇总库。')
            ),
            h('h3', null, '支持的引文'),
            h('p', null, '数字方括号（如 [1]）、括号型作者-年份（如 (Fei et al., 2025)）、Word 上标数字，以及 Word 脚注/尾注中的引文。叙述式作者-年份（如 Smith et al. (2020)）尚未支持。'),
            h('h3', null, '批注与安全提示'),
            h('p', null, '只有同时包含作者、题名、期刊名和 DOI，且与文献库核对通过的顶层批注才会转为引文；其余批注保持原样。本插件不保证批注内容正确，也不保证所有批注都是引文，请提交前人工复核。'),
            h('p', null, '原论文和原 EndNote 库不会被修改；生成的 Word 稿、报告和隔离库副本都位于任务文件夹。底部 Token 用量来自 DSH 的 dsh-usage-billing 统计；本插件不调用大模型。'),
            h('div', { className: 'enh-modal-actions' },
              h('button', { className: 'enh-btn', type: 'button', onClick: () => setGuideOpen(false) }, '关闭'),
              h('button', { className: 'enh-btn primary', type: 'button', onClick: dismissGuide }, '不再提示')
            )
          )
        ) : null
      )
    }

    return {
      inject: ['slots'],
      apply(ctx) {
        ctx.slots.inject('main', () => ctx.slots.register({
          name: 'main', key: 'endnote-helper', label: () => 'EndNote 辅助',
        }, () => h(Panel)))
        ctx.slots.inject('sidebar.panellist', () => ctx.slots.register({
          name: 'sidebar.panellist', id: 'endnote-helper', order: 20, label: () => 'EndNote 辅助',
        }, owner => h(StyleIcon, { size: owner && owner.size ? owner.size : 22 })))
      },
    }
  },
})
